VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS109 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   16995
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11850
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   16995
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdEstimate 
      Caption         =   "Estimate"
      Height          =   375
      Left            =   5520
      TabIndex        =   120
      Top             =   6720
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Frame fraPVEstimate 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   3105
      Left            =   90
      TabIndex        =   75
      Top             =   11970
      Width           =   11505
      Begin VB.Frame fraPVEstimateD 
         BackColor       =   &H00FFFFFF&
         Height          =   1725
         Left            =   90
         TabIndex        =   77
         Top             =   1290
         Width           =   11325
         Begin VB.CommandButton cmdEditEstimateD 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9900
            TabIndex        =   86
            Top             =   180
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Left            =   2010
            TabIndex        =   76
            TabStop         =   0   'False
            Top             =   210
            Width           =   765
            _ExtentX        =   1349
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
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Left            =   2790
            TabIndex        =   79
            TabStop         =   0   'False
            Top             =   210
            Width           =   5175
            _ExtentX        =   9128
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
         Begin EMS.SmartTextBox txtUseAmt 
            Height          =   315
            Left            =   5910
            TabIndex        =   83
            Top             =   930
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtExpenseName 
            Height          =   315
            Left            =   2010
            TabIndex        =   90
            TabStop         =   0   'False
            Top             =   570
            Width           =   3585
            _ExtentX        =   6324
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
         Begin EMS.SmartTextBox txtExpBudgetType 
            Height          =   315
            Left            =   7170
            TabIndex        =   87
            TabStop         =   0   'False
            Top             =   570
            Width           =   2565
            _ExtentX        =   4524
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
         Begin EMS.SmartTextBox txtVatAmt 
            Height          =   315
            Left            =   5910
            TabIndex        =   85
            Top             =   1290
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtVatRate 
            Height          =   315
            Left            =   8550
            TabIndex        =   84
            Top             =   930
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   99
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtDebitAmt 
            Height          =   315
            Left            =   2010
            TabIndex        =   82
            TabStop         =   0   'False
            Top             =   930
            Width           =   1755
            _ExtentX        =   3096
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
         Begin EMS.SmartTextBox txtNoVatAmt 
            Height          =   315
            Left            =   2010
            TabIndex        =   96
            TabStop         =   0   'False
            Top             =   1290
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtIncludeVatAmt 
            Height          =   315
            Left            =   8550
            TabIndex        =   99
            TabStop         =   0   'False
            Top             =   1290
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxLength       =   16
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมทั้งสิ้น"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7755
            TabIndex        =   100
            Top             =   1350
            Width           =   675
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "VAT"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5460
            TabIndex        =   98
            Top             =   1350
            Width           =   345
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ก่อน Vat"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1245
            TabIndex        =   97
            Top             =   1350
            Width           =   630
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "%"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9360
            TabIndex        =   95
            Top             =   990
            Width           =   120
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวม VAT"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7770
            TabIndex        =   94
            Top             =   990
            Width           =   675
         End
         Begin VB.Label lblExpBudgetType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5760
            TabIndex        =   89
            Top             =   630
            Width           =   1320
         End
         Begin VB.Label lblExpenseName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายการค่าใช้จ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   735
            TabIndex        =   88
            Top             =   630
            Width           =   1185
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ต้องจ่ายจริง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4155
            TabIndex        =   81
            Top             =   990
            Width           =   1665
         End
         Begin VB.Label lblDebitAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ประมาณการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   195
            TabIndex        =   80
            Top             =   990
            Width           =   1725
         End
         Begin VB.Label lblAccCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1290
            TabIndex        =   78
            Top             =   270
            Width           =   630
         End
      End
      Begin GridEX20.GridEX grdPVEstD 
         Height          =   1155
         Left            =   90
         TabIndex        =   92
         Top             =   120
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   2037
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS109.frx":0000
         FormatStyle(2)  =   "frmACCS109.frx":015C
         FormatStyle(3)  =   "frmACCS109.frx":020C
         FormatStyle(4)  =   "frmACCS109.frx":02C0
         FormatStyle(5)  =   "frmACCS109.frx":0398
         FormatStyle(6)  =   "frmACCS109.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS109.frx":0530
      End
   End
   Begin VB.Frame fraBorrow 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2625
      Left            =   90
      TabIndex        =   57
      Top             =   7170
      Width           =   11505
      Begin VB.CommandButton cmdFindBorrow 
         Caption         =   "..."
         Height          =   315
         Left            =   3270
         TabIndex        =   58
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtAmount1 
         Height          =   315
         Left            =   8520
         TabIndex        =   59
         Top             =   1135
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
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
      End
      Begin EMS.SmartTextBox txtDetail 
         Height          =   555
         Left            =   1590
         TabIndex        =   60
         Top             =   518
         Width           =   9465
         _ExtentX        =   16695
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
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
      Begin EMS.SmartTextBox txtPayee2_2 
         Height          =   315
         Left            =   1590
         TabIndex        =   61
         Top             =   1510
         Width           =   5595
         _ExtentX        =   9869
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
         DisableForeColor=   0
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtAmount2 
         Height          =   315
         Left            =   8520
         TabIndex        =   62
         Top             =   1510
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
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
      End
      Begin EMS.SmartTextBox txtTotalAmount 
         Height          =   315
         Left            =   8520
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   1885
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   9999999999999.99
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
      Begin EMS.SmartTextBox txtBorrowNO 
         Height          =   315
         Left            =   1590
         TabIndex        =   64
         Top             =   150
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPayee2_1 
         Height          =   315
         Left            =   1590
         TabIndex        =   65
         Top             =   1135
         Width           =   5595
         _ExtentX        =   9869
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
         DisableForeColor=   0
         MaxLength       =   100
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
      Begin VB.Label lblAmount1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7620
         TabIndex        =   72
         Top             =   1195
         Width           =   765
      End
      Begin VB.Label lblPayTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จ่ายให้ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   975
         TabIndex        =   71
         Top             =   1195
         Width           =   510
      End
      Begin VB.Label lblDetail 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   675
         TabIndex        =   70
         Top             =   580
         Width           =   810
      End
      Begin VB.Label lblAmount2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7620
         TabIndex        =   69
         Top             =   1570
         Width           =   765
      End
      Begin VB.Label lblPayTo2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จ่ายให้ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   68
         Top             =   1570
         Width           =   510
      End
      Begin VB.Label lblTotalAmout 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8100
         TabIndex        =   67
         Top             =   1945
         Width           =   285
      End
      Begin VB.Label lblNO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่สัญญาฯ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   66
         Top             =   210
         Width           =   885
      End
   End
   Begin VB.Frame fraOther 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1965
      Left            =   120
      TabIndex        =   50
      Top             =   9930
      Width           =   11505
      Begin VB.CommandButton cmdSupplier 
         Caption         =   "..."
         Height          =   315
         Left            =   10680
         TabIndex        =   93
         Top             =   770
         Width           =   375
      End
      Begin EMS.SmartTextBox txtPayee4 
         Height          =   315
         Left            =   2430
         TabIndex        =   51
         Top             =   770
         Width           =   8170
         _ExtentX        =   14420
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
         DisableForeColor=   0
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtAmout4 
         Height          =   315
         Left            =   1590
         TabIndex        =   52
         Top             =   1140
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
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
      End
      Begin EMS.SmartTextBox txtDetail4 
         Height          =   555
         Left            =   1590
         TabIndex        =   53
         Top             =   150
         Width           =   9465
         _ExtentX        =   16695
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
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
      Begin EMS.SmartTextBox txtVatRate4 
         Height          =   315
         Left            =   5020
         TabIndex        =   108
         Top             =   1140
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   99
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtSumVat 
         Height          =   315
         Left            =   5025
         TabIndex        =   110
         Top             =   1510
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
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
      End
      Begin EMS.SmartTextBox txtNoVat 
         Height          =   315
         Left            =   1590
         TabIndex        =   111
         TabStop         =   0   'False
         Top             =   1510
         Width           =   1755
         _ExtentX        =   3096
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      End
      Begin EMS.SmartTextBox txtSupplierCode 
         Height          =   315
         Left            =   1590
         TabIndex        =   121
         TabStop         =   0   'False
         Top             =   770
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5880
         TabIndex        =   114
         Top             =   1200
         Width           =   120
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ก่อน VAT"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   765
         TabIndex        =   113
         Top             =   1570
         Width           =   705
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "VAT"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4590
         TabIndex        =   112
         Top             =   1570
         Width           =   345
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รวม VAT"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4260
         TabIndex        =   109
         Top             =   1200
         Width           =   675
      End
      Begin VB.Label lblDetailSalary 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   675
         TabIndex        =   56
         Top             =   195
         Width           =   810
      End
      Begin VB.Label lblPayTo_Salary 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จ่ายให้"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1020
         TabIndex        =   55
         Top             =   830
         Width           =   465
      End
      Begin VB.Label lblAmount_Salary 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   720
         TabIndex        =   54
         Top             =   1200
         Width           =   765
      End
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   21
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4170
      TabIndex        =   22
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   20
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraF128 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4700
         Left            =   90
         TabIndex        =   28
         Top             =   1530
         Width           =   11535
         Begin EMS.SmartTextBox txtRemarkF128 
            Height          =   315
            Left            =   1350
            TabIndex        =   10
            Top             =   90
            Width           =   7635
            _ExtentX        =   13467
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   -1  'True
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
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   9570
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   2560
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   1
            NoChange        =   -1  'True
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
         Begin VB.Frame Frame5 
            BackColor       =   &H00FFFFFF&
            Height          =   1545
            Left            =   0
            TabIndex        =   44
            Top             =   3000
            Width           =   11505
            Begin VB.CommandButton cmdAddDetail 
               Caption         =   "เพิ่มรายการ"
               Height          =   315
               Left            =   10080
               TabIndex        =   17
               Top             =   270
               Width           =   1335
            End
            Begin VB.CommandButton cmdFindF128 
               Caption         =   "..."
               Height          =   315
               Left            =   3750
               TabIndex        =   13
               Top             =   225
               Width           =   375
            End
            Begin EMS.SmartTextBox txtAmountDetail 
               Height          =   315
               Left            =   1590
               TabIndex        =   15
               TabStop         =   0   'False
               Top             =   950
               Width           =   2115
               _ExtentX        =   3731
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxLength       =   21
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
            Begin EMS.SmartTextBox txtF128 
               Height          =   315
               Left            =   1590
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   225
               Width           =   2115
               _ExtentX        =   3731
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
            Begin EMS.SmartTextBox txtF128_PAYEE 
               Height          =   315
               Left            =   1590
               TabIndex        =   14
               TabStop         =   0   'False
               Top             =   585
               Width           =   6405
               _ExtentX        =   11298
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
            Begin EMS.SmartTextBox txtDateDetail 
               Height          =   315
               Left            =   4680
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   225
               Width           =   1185
               _ExtentX        =   2090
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
            Begin VB.CommandButton cmdDeleteDetail 
               Caption         =   "ลบรายการ"
               Height          =   315
               Left            =   10080
               TabIndex        =   26
               Top             =   990
               Width           =   1335
            End
            Begin VB.CommandButton cmdCancelDetail 
               Caption         =   "ยกเลิกรายการ"
               Height          =   315
               Left            =   10080
               TabIndex        =   18
               Top             =   990
               Width           =   1335
            End
            Begin VB.CommandButton cmdSaveDetail 
               Caption         =   "บันทึกรายการ"
               Height          =   315
               Left            =   10080
               TabIndex        =   16
               Top             =   630
               Width           =   1335
            End
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   10080
               TabIndex        =   74
               Top             =   630
               Width           =   1335
            End
            Begin EMS.SmartTextBox txtDebitDate 
               Height          =   315
               Left            =   6810
               TabIndex        =   106
               TabStop         =   0   'False
               Top             =   225
               Width           =   1185
               _ExtentX        =   2090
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
            Begin EMS.SmartTextBox txtMapAccCode 
               Height          =   315
               Left            =   6570
               TabIndex        =   119
               TabStop         =   0   'False
               Top             =   945
               Visible         =   0   'False
               Width           =   1425
               _ExtentX        =   2514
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
            Begin VB.Label lblMapAccCode 
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสรายการลงบัญชีใบสำคัญค้างจ่าย"
               Height          =   195
               Left            =   3960
               TabIndex        =   118
               Top             =   1010
               Visible         =   0   'False
               Width           =   2535
            End
            Begin VB.Label lblDebitDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่หักเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5940
               TabIndex        =   107
               Top             =   285
               Width           =   810
            End
            Begin VB.Label lblF128 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "เลขที่ พ.1-28"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   615
               TabIndex        =   48
               Top             =   285
               Width           =   870
            End
            Begin VB.Label lblAmountDetail 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "จำนวนเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   720
               TabIndex        =   47
               Top             =   1010
               Width           =   765
            End
            Begin VB.Label lblDateDetail 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4290
               TabIndex        =   46
               Top             =   285
               Width           =   360
            End
            Begin VB.Label lblSupplier 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "ผู้ขาย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1110
               TabIndex        =   45
               Top             =   640
               Width           =   375
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1995
            Left            =   0
            TabIndex        =   11
            Top             =   510
            Width           =   11505
            _ExtentX        =   20294
            _ExtentY        =   3519
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmACCS109.frx":0708
            FormatStyle(2)  =   "frmACCS109.frx":0864
            FormatStyle(3)  =   "frmACCS109.frx":0914
            FormatStyle(4)  =   "frmACCS109.frx":09C8
            FormatStyle(5)  =   "frmACCS109.frx":0AA0
            FormatStyle(6)  =   "frmACCS109.frx":0B58
            ImageCount      =   0
            PrinterProperties=   "frmACCS109.frx":0C38
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   300
            TabIndex        =   49
            Top             =   150
            Width           =   975
         End
         Begin VB.Label lblTotal 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวม"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8730
            TabIndex        =   30
            Top             =   2620
            Width           =   735
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   150
         TabIndex        =   31
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label lblUpdateDateTime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   37
            Top             =   60
            Width           =   915
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   60
            Width           =   555
         End
         Begin VB.Label lblCreateDateTime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   38
            Top             =   60
            Width           =   855
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   36
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1515
         Left            =   120
         TabIndex        =   40
         Top             =   120
         Width           =   11535
         Begin VB.Frame fraPayeeType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทผู้รับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   1095
            Left            =   9570
            TabIndex        =   115
            Top             =   100
            Width           =   1935
            Begin VB.OptionButton optInPay 
               BackColor       =   &H00FFFFFF&
               Caption         =   "บุคคลของหน่วยงาน"
               Height          =   255
               Left            =   120
               TabIndex        =   117
               Top             =   660
               Width           =   1695
            End
            Begin VB.OptionButton optOutPay 
               BackColor       =   &H00FFFFFF&
               Caption         =   "บุคคลภายนอก"
               Height          =   255
               Left            =   120
               TabIndex        =   116
               Top             =   320
               Width           =   1335
            End
         End
         Begin VB.Frame fraOpt3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เดือนปีที่จ่ายค่าจ้าง"
            ForeColor       =   &H00000000&
            Height          =   735
            Left            =   6465
            TabIndex        =   101
            Top             =   100
            Width           =   2955
            Begin VB.ComboBox cboMonthOpt3 
               Height          =   315
               Left            =   500
               Style           =   2  'Dropdown List
               TabIndex        =   102
               Top             =   300
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearOpt3 
               Height          =   315
               Left            =   2240
               TabIndex        =   103
               Top             =   300
               Width           =   620
               _ExtentX        =   1085
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
               MaxLength       =   4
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
            Begin VB.Label lblYearOpt3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   2000
               TabIndex        =   105
               Top             =   330
               Width           =   170
            End
            Begin VB.Label lblMonthOpt3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   90
               TabIndex        =   104
               Top             =   330
               Width           =   390
            End
         End
         Begin VB.CheckBox chkPVEstimateFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประมาณการค่าใช้จ่าย"
            Height          =   255
            Left            =   7545
            TabIndex        =   91
            Top             =   920
            Width           =   1875
         End
         Begin VB.OptionButton op4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อื่นๆ"
            Height          =   255
            Left            =   6050
            TabIndex        =   9
            Top             =   920
            Width           =   675
         End
         Begin VB.OptionButton op3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินค่าจ้างฯ"
            Height          =   255
            Left            =   4860
            TabIndex        =   8
            Top             =   920
            Width           =   1095
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2070
            TabIndex        =   2
            Top             =   120
            Width           =   375
         End
         Begin VB.OptionButton op2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินยืมฯ"
            Height          =   255
            Left            =   3795
            TabIndex        =   7
            Top             =   920
            Width           =   975
         End
         Begin VB.OptionButton op1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวม พ.1-28 เป็นใบสำคัญจ่าย"
            Height          =   255
            Left            =   1320
            TabIndex        =   6
            Top             =   920
            Width           =   2415
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   5880
            Picture         =   "frmACCS109.frx":0E10
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   495
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Left            =   4710
            TabIndex        =   4
            Top             =   495
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPV 
            Height          =   315
            Left            =   1320
            TabIndex        =   3
            Top             =   495
            Width           =   2535
            _ExtentX        =   4471
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2490
            TabIndex        =   27
            Top             =   135
            Width           =   3750
            _ExtentX        =   6615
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1320
            TabIndex        =   1
            Top             =   135
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   480
            TabIndex        =   43
            Top             =   180
            Width           =   720
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3960
            TabIndex        =   42
            Top             =   555
            Width           =   660
         End
         Begin VB.Label lblPV 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบสำคัญจ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   -120
            TabIndex        =   41
            Top             =   555
            Width           =   1335
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   25
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   24
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   23
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS109"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS109"
Private Const SCREEN_ID As String = gA1_FORM_PV_CODE
Private Const TITLE_NAME As String = "จัดทำใบสำคัญจ่าย"

Private Const PV_TYPE_OP1 = "1"
Private Const PV_TYPE_OP2 = "2"
Private Const PV_TYPE_OP3 = "3"
Private Const PV_TYPE_OP4 = "4"

Public Event UnloadForm()

Private Enum COL
   C_DEBIT_ID = 0
   C_PAY_PERIOD_NO
   C_DOC_NO
   C_DOC_DATE
   C_PAYEE
   C_TOTAL_AMT
   C_NO
   C_REQ_TYPE
   C_F128_ID
   C_E6_F128_ID
   C_E10_F128_ID
   C_E11_F128_1_ID
   C_E11_F109_ID
   C_E11_F128_ID
   C_DEBIT_DATE
   C_DEBIT_AMT
   C_MAP_ACC_CODE
   C_BUDGET_YEAR
   C_COUNT
End Enum

Private Enum COL_EST
   C_ACC_CODE
   C_ACC_NAME
   C_EXPENSE_NAME
   C_BUDGET_TYPE
   C_DEBIT_AMT
   C_USE_AMT
   C_VAT_AMT
   C_ACC_ID
   C_EXP_ID
   C_DEBIT_D_ID
   C_DEBIT_ID
   C_BUDGET_YEAR
   C_VAT_RATE
   C_COUNT
End Enum

Private Enum COL_REFDOC
   C_REF_DOC_TYPE
   C_REF_DOC_NO
   C_REF_DOC_NO_TYPE_P
   C_REF_DOC_ID
   C_REF_E11_F109_ID
   C_REF_E11_F128_ID
   C_ORG_CODE
   C_DOC_REQ_TYPE
   C_REF_DOC_AMT
   C_RESERVE_ID
   C_PAYEE
   C_REF_DOC_DATE
   C_PAY_PERIOD_NO
   C_PAY_TYPE
   C_PAY_TYPE_P_AMT
   C_F128_1_PAY_AMT
   C_DEBIT_ID
   C_DEBIT_DATE
   C_ORG_CENTER_FLAG
   C_MAP_ACC_CODE
   C_BUDGET_YEAR
   C_COUNT
End Enum

Private mLockUIForEvent As Boolean

Private mOrgFullCode As String
Private mOrgName As String
Private mPVNo As String
Private mPVDate As String
Private mOpType As String
Private mRemark As String
Private mBorrowDocNo As String
Private mPayee1 As String
Private mSupplierCode As String
Private sPayAmt1 As String
Private mPayee2 As String
Private mPayAmt2 As String
Private mTotalAmt As String
Private mDocStatus As String
Private mPVEstimateFlag As String
Private mPVEstimateStatus As String
Private mWageMonth As String
Private mWageYear As String

Private mVatRate4 As String
Private mVatAmt4 As String
Private mAmtNoVat As String

Private mF128DocReqType As String
Private mF128_ID As String
Private mF128Payee As String
Private mF128TotalAmount As String
Private mF128DocNo As String
Private mF128RealDocNo As String
Private mF128DocDate As String

Private mF128DebitID As String
Private mF128DebitAmt As String
Private mF128DebitDate As String
Private mF128PayPeriodNo As String
Private mF128MapAccCode As String
Private mF128BudgetYear  As String
Private pPayeeType As String

Private s_SUPPLIER_ID As String
Private mBorrowID As String
Private mPV_ID As String
Private mFormWaring As Boolean
Private lstMode As Enum_ScrMode
Private iMode As Enum_ScrMode

Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArrayDel As CgrdArray

Private mCArrayEst As CgrdArray
Private mCGridExEst As CGridEX
Private mCollectP128 As Boolean
Private mMultiSelectF128 As Boolean

Public Function SetReadyToBorrow(pBorrowID As String, pBorrowNo As String) As Boolean
On Error GoTo ErrHandle

   Call OnAddClick

   op2.value = True
   txtBorrowNO.text = pBorrowNo
   mBorrowID = pBorrowID
   
   If Not GetBorrowDetail Then
      GoTo BEFORE_EXIT
   End If
   
SetReadyToBorrow = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetReadyToBorrow")
   Err.Raise gErrhandler.LastErrNo, "SetReadyToBorrow", gErrhandler.LastErrMsg
End Function

Private Sub OnAddClick()
On Error GoTo ErrHandle

   Call ClearField(True)
   Call DisableField(False, True, True)
   
   iMode = Add
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   If mCollectP128 Then
      op1.value = True
      Call SelectOp1
   Else
      op1.Enabled = False
      op1.value = False
      op2.value = True
      op2_Click
   End If

   grdData.Enabled = True
   cmdAddDetail.Enabled = True
   
   If gUser.ORG_CENTER = "Y" Then
        mskOrg.Enabled = True
        cmdFind.Enabled = True
        mLock.UnlockUI
        If mskOrg.Visible And mskOrg.Enabled Then
           mskOrg.SetFocus
        End If
        If op4.value Then
          chkPVEstimateFlag.Visible = True
          chkPVEstimateFlag.Enabled = True
          chkPVEstimateFlag.value = UNCHECKED
        End If
   ElseIf gUser.ORG_CENTER = "N" Then
        mskOrg.Enabled = False
        cmdFind.Enabled = False
        mLock.UnlockUI
        If txtPV.Visible And txtPV.Enabled Then
           txtPV.SetFocus
        End If
        chkPVEstimateFlag.value = UNCHECKED
        chkPVEstimateFlag.Visible = False
   End If

   cmdFindBorrow.Enabled = True
   cmdCalen.Enabled = True
   
   SetFocusFirstTabIndex

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnAddClick")
   Err.Raise gErrhandler.LastErrNo, "OnAddClick", gErrhandler.LastErrMsg
End Sub

Private Sub chkPVEstimateFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   cmdSupplier.Visible = True
   cmdSupplier.Enabled = True
   txtPayee4.Enabled = True
   txtSupplierCode.Enabled = False
   txtVatRate4.Visible = Not CBool(chkPVEstimateFlag.value)
   txtNoVat.Visible = Not CBool(chkPVEstimateFlag.value)
   txtSumVat.Visible = Not CBool(chkPVEstimateFlag.value)
   Label8.Visible = Not CBool(chkPVEstimateFlag.value)
   Label9.Visible = Not CBool(chkPVEstimateFlag.value)
   Label10.Visible = Not CBool(chkPVEstimateFlag.value)
   Label11.Visible = Not CBool(chkPVEstimateFlag.value)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkPVEstimateFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnAddClick
   mPV_ID = ""
   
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

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle

   Call DisableField(False, False, False)
   Call ClearDetailField
   
   cmdFindF128.Enabled = True
   txtRemarkF128.Locked = False
   mskDate.Enabled = True
   grdData.Enabled = False
   
   lstMode = Add
   mMultiSelectF128 = True
   Call SetDetailMode(lstMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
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
   
   Call ClickCalendar(mskDate)
   If mskDate.Visible And mskDate.Enabled Then
      mskDate.SetFocus
   End If
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mLockUIForEvent = True
   
   If iMode = Add Then
      Call DisableField(True, False, False)
      Call ClearField(True)
      
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)

   If mCollectP128 Then
      op1.value = True
      Call SelectOp1
   Else
      op1.Enabled = False
      op1.value = False
      op2.value = True
      op2_Click
   End If

   ElseIf iMode = edit Then
      Call DisableField(True, False, False)
      
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetLocalMode(iMode)
      
      Call ClearField
      Call ClearDetailField
      
      If Not LoadGetPV Then GoTo BEFORE_EXIT
   End If
   
   lstMode = Initial
   Call SetDetailMode(lstMode)
   
   cmdFind.Enabled = False
   mskOrg.Enabled = False
   cmdFindBorrow.Enabled = False
   cmdCalen.Enabled = False
   mMultiSelectF128 = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   mLockUIForEvent = False
   Exit Sub
ErrHandle:
   mLockUIForEvent = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle

   txtF128.text = ""
   txtDateDetail.text = ""
   txtF128_PAYEE.text = ""
   txtAmountDetail.text = ""
   txtMapAccCode.text = ""
   
   txtDebitDate.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   op1.Enabled = True
   op2.Enabled = True
   op3.Enabled = True
   op4.Enabled = True
   mskDate.Enabled = True
   cmdCalen.Enabled = True
   txtPV.Locked = False
   cboMonthOpt3.Enabled = True
   txtYearOpt3.Locked = False
      
   If mCArray.ItemCount > 0 Then
      Call SetDetailMode(Ready)
      If iMode = edit Then
         Call DisableField(False, True, False)
      ElseIf iMode = Add Then
         Call DisableField(False, True, True)
      End If
   Else
      Call SetDetailMode(Initial)
      Call ClearDetailField
   End If
   
   cmdAddDetail.Enabled = True
   grdData.Enabled = True
   cmdSave.Enabled = True
   cmdCancel.Enabled = True
   mMultiSelectF128 = False

   'If gUser.ORG_CENTER = "Y" Then
   '   cmdFind.Enabled = True
   '   mskOrg.Enabled = True
   'End If
   
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบสำคัญจ่าย"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField(True)
   mPV_ID = ""
   
   iMode = Initial
   lstMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(lstMode)
   
   cmdFindBorrow.Enabled = False
   cmdCalen.Enabled = False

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

Private Sub ClearDetail()
On Error GoTo ErrHandle

   txtF128.text = ""
   txtDateDetail.text = ""
   txtDebitDate.text = ""
   txtF128_PAYEE.text = ""
   txtAmountDetail.text = ""
   txtMapAccCode.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายการ พ.1-28 "), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   If Not (grdData.row < 0) And Not (grdData.row > grdData.ItemCount) Then
      Call keepRecDel
      mCArray.Remove (grdData.row)
   End If
   
   Call ClearDetail
   
   mCGridEX.Rebind
   Call SumTotalAmount
   
   If grdData.row = 0 Then
      lstMode = Initial
   Else
      lstMode = Ready
   End If
   
   Call FillData
   Call SetDetailMode(lstMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call DisableField(False, False, False)

   iMode = edit
   lstMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(lstMode)
   
   txtBorrowNO.Locked = True
   'mskDate.Enabled = True
   'cmdCalen.Enabled = True
   grdData.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim iDel As Integer
Dim grdDataRow As Integer
   grdDataRow = grdData.row

   If Not ValidateDetail(VALIDATE_UPDATE) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.C_COUNT) As String
   
   If mF128DocReqType = gDOC_REQ_TYPE_E6 Then
      mCArray(grdDataRow, COL.C_E6_F128_ID) = mF128_ID
      mCArray(grdDataRow, COL.C_E10_F128_ID) = ""
      mCArray(grdDataRow, COL.C_F128_ID) = ""
      mCArray(grdDataRow, COL.C_E11_F128_1_ID) = ""
      
   ElseIf mF128DocReqType = gDOC_REQ_TYPE_E10 Then
      mCArray(grdDataRow, COL.C_E10_F128_ID) = mF128_ID
      mCArray(grdDataRow, COL.C_E6_F128_ID) = ""
      mCArray(grdDataRow, COL.C_F128_ID) = ""
      mCArray(grdDataRow, COL.C_E11_F128_1_ID) = ""
   
   ElseIf mF128DocReqType = gDOC_REQ_TYPE_A1 Then
      mCArray(grdDataRow, COL.C_F128_ID) = mF128_ID
      mCArray(grdDataRow, COL.C_E6_F128_ID) = ""
      mCArray(grdDataRow, COL.C_E10_F128_ID) = ""
      mCArray(grdDataRow, COL.C_E11_F128_1_ID) = ""
      
   ElseIf mF128DocReqType = gDOC_REQ_TYPE_E11 Then
      mCArray(grdDataRow, COL.C_F128_ID) = ""
      mCArray(grdDataRow, COL.C_E6_F128_ID) = ""
      mCArray(grdDataRow, COL.C_E10_F128_ID) = ""
      mCArray(grdDataRow, COL.C_E11_F128_1_ID) = mF128_ID
   End If

   mCArray(grdDataRow, COL.C_DOC_NO) = mF128DocNo
   If InStr(mF128DocDate, "/") = 0 Then
      mCArray(grdDataRow, COL.C_DOC_DATE) = ThaiDate(mF128DocDate)
   End If
   mCArray(grdDataRow, COL.C_PAYEE) = mF128Payee
   mCArray(grdDataRow, COL.C_MAP_ACC_CODE) = mF128MapAccCode
   mCArray(grdDataRow, COL.C_TOTAL_AMT) = Format_Number(mF128TotalAmount)
   mCArray(grdDataRow, COL.C_REQ_TYPE) = mF128DocReqType
   
   mCArray(grdDataRow, COL.C_DEBIT_ID) = mF128DebitID
   mCArray(grdDataRow, COL.C_DEBIT_DATE) = mF128DebitDate
   mCArray(grdDataRow, COL.C_PAY_PERIOD_NO) = mF128PayPeriodNo
   mCArray(grdDataRow, COL.C_BUDGET_YEAR) = mF128BudgetYear
   
   If Not mCArrayDel Is Nothing Then
      iDel = mCArrayDel.FindPattern(COL.C_DEBIT_ID, mF128DebitID)
      If iDel > 0 Then
           mCArrayDel.Remove (iDel)
      End If
   End If
   
   mCGridEX.RefreshRowIndex (grdDataRow)
   Call SumTotalAmount

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditEstimateD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim grdDataRow As Integer
   grdDataRow = grdPVEstD.row

   If ToDbl(txtUseAmt.text) > mCArrayEst(grdPVEstD.row, COL_EST.C_DEBIT_AMT) Then
      MsgBox "ระบุจำนวนเงินที่ต้องจ่ายจริง มากกว่าจำนวนเงินที่หักงบประมาณ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtUseAmt.Enabled Then txtUseAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   mCArrayEst(grdPVEstD.row, COL_EST.C_USE_AMT) = txtUseAmt.text
   mCArrayEst(grdPVEstD.row, COL_EST.C_VAT_AMT) = txtVatAmt.text
   mCArrayEst(grdPVEstD.row, COL_EST.C_VAT_RATE) = txtVatRate.text
   
   grdPVEstD.RefreshRowIndex (grdDataRow)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditEstimateD_Click")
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, ONLY_CENTER_ORG)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindF128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS140
   Set frm = New frmACCS140

   Dim F128_1_ID As String
   Dim i As Long

   F128_1_ID = mCArrayDel(0, COL.C_E11_F128_1_ID)
   frm.P_FROM_PV = True
   frm.P_LOCK_ORG = True
   frm.P_PV_ID = mPV_ID
   frm.P_ORG_FULLCODE = mClsOrg.ORG_FULLCODE
   frm.P_ORG_NAME = mClsOrg.Org_Name
   frm.P_ORG_ID = mClsOrg.ORG_ID
   frm.P_ORG_CODE = mClsOrg.ORG_FULLCODE
   frm.P_BUDGET_YEAR = gUser.Default_Budget_Year

   frm.P_MAIN_ARRAY = mCArray
   frm.P_DEL_ARRAY = mCArrayDel

   frm.P_CONST_DEBIT_ID_COLUMN_NO = COL.C_DEBIT_ID
   frm.P_CONST_PAYEE_COLUMN_NO = COL.C_PAYEE
   frm.P_CONST_MAP_ACC_CODE_COLUMN_NO = COL.C_MAP_ACC_CODE
   frm.P_CONST_BUDGET_YEAR_COLUMN_NO = COL.C_BUDGET_YEAR

   frm.P_MULTI_SELECT = mMultiSelectF128

   
   frm.Show vbModal

   Dim clsDebitDoc As clsDebitRefDoc
   Dim mCArrayRefDoc As CgrdArray
   ReDim pData(COL.C_COUNT) As String

   If frm.P_DIALOG_RESULT = vbOK Then
      Set clsDebitDoc = frm.P_DEBIT_REF_DOC
      If mMultiSelectF128 Then
         Set mCArrayRefDoc = frm.P_CARRAY_REF_DOC
         Call mCArrayRefDoc.init(COL_REFDOC.C_COUNT)

         For i = 1 To mCArrayRefDoc.ItemCount
            pData(COL.C_PAYEE) = mCArrayRefDoc(i, COL_REFDOC.C_PAYEE)
            pData(COL.C_REQ_TYPE) = mCArrayRefDoc(i, COL_REFDOC.C_DOC_REQ_TYPE)

            Select Case pData(COL.C_REQ_TYPE)
               Case gDOC_REQ_TYPE_A1
                  pData(COL.C_F128_ID) = mCArrayRefDoc(i, COL_REFDOC.C_REF_DOC_ID)
               Case gDOC_REQ_TYPE_E6
                  pData(COL.C_E6_F128_ID) = mCArrayRefDoc(i, COL_REFDOC.C_REF_DOC_ID)
               Case gDOC_REQ_TYPE_E10
                  pData(COL.C_E10_F128_ID) = mCArrayRefDoc(i, COL_REFDOC.C_REF_DOC_ID)
               Case gDOC_REQ_TYPE_E11
                  pData(COL.C_E11_F128_1_ID) = mCArrayRefDoc(i, COL_REFDOC.C_REF_DOC_ID)
            End Select

            pData(COL.C_DOC_NO) = mCArrayRefDoc(i, COL_REFDOC.C_REF_DOC_NO_TYPE_P)
            pData(COL.C_TOTAL_AMT) = Format_Number(mCArrayRefDoc(i, COL_REFDOC.C_REF_DOC_AMT))
            pData(COL.C_DOC_DATE) = ThaiDate(mCArrayRefDoc(i, COL_REFDOC.C_REF_DOC_DATE))
            pData(COL.C_DEBIT_ID) = mCArrayRefDoc(i, COL_REFDOC.C_DEBIT_ID)
            pData(COL.C_DEBIT_DATE) = mCArrayRefDoc(i, COL_REFDOC.C_DEBIT_DATE)
            pData(COL.C_PAY_PERIOD_NO) = mCArrayRefDoc(i, COL_REFDOC.C_PAY_PERIOD_NO)
            pData(COL.C_MAP_ACC_CODE) = mCArrayRefDoc(i, COL_REFDOC.C_MAP_ACC_CODE)
            pData(COL.C_BUDGET_YEAR) = mCArrayRefDoc(i, COL_REFDOC.C_BUDGET_YEAR)

            If Not mCArray.Add(pData) Then GoTo BEFORE_EXIT
            mCGridEX.Rebind
         Next i

         Call SetDetailMode(Ready)
         grdData.Enabled = True
         Call FillData
         Call SumTotalAmount
         mMultiSelectF128 = False
      Else
         mF128Payee = clsDebitDoc.PAYEE
         mF128DocReqType = clsDebitDoc.DOC_REQ_TYPE
         mF128_ID = clsDebitDoc.REF_DOC_ID
         mF128DocNo = clsDebitDoc.REF_DOC_NO_TYPE_P
         mF128TotalAmount = clsDebitDoc.REF_DOC_AMT
         mF128DocDate = clsDebitDoc.REF_DOC_DATE
         mF128DebitID = clsDebitDoc.DEBID_ID
         mF128DebitDate = clsDebitDoc.DEBIT_DATE
         mF128PayPeriodNo = clsDebitDoc.PAY_PERIOD_NO
         mF128MapAccCode = clsDebitDoc.MAP_ACC_CODE
         mF128BudgetYear = clsDebitDoc.BUDGET_YEAR

         txtF128.text = mF128DocNo
         txtDateDetail.text = ThaiDate(mF128DocDate)
         txtDebitDate.text = ThaiDate(mF128DebitDate)
         txtF128_PAYEE.text = mF128Payee
         txtAmountDetail.text = Format_Number(mF128TotalAmount)
         txtMapAccCode.text = mF128MapAccCode
      End If
   End If

BEFORE_EXIT:
   Set clsDebitDoc = Nothing
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set clsDebitDoc = Nothing
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindBorrow_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS186
Set frm = New frmACCS186
   
   frm.P_ORG_CODE = mskOrg.text
   frm.P_ORG_ID = mClsOrg.ORG_ID
   frm.P_ORG_NAME = txtOrgName.text
   frm.P_COMPLETE_FLAG = True
   
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      mClsOrg.ORG_ID = frm.P_ORG_ID
      mskOrg.text = Format_OrgAddress(frm.P_ORG_FULLCODE)
      txtOrgName.text = frm.P_ORG_NAME
      txtBorrowNO.text = frm.P_DOC_NO
      mBorrowID = frm.P_BORROW_ID
      
      If Not GetBorrowDetail Then
        Call Unload(frm)
        GoTo BEFORE_EXIT
      End If
   End If
   
   Call Unload(frm)

Set frm = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindBorrow")
   Err.Raise gErrhandler.LastErrNo, "cmdFindBorrow", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mLockUIForEvent = True
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   Call ClearDetailField
   Call ClearField
   
   If Not LoadGetPV Then GoTo BEFORE_EXIT
   
   Call DisableField(True, False, False)
   
   iMode = Ready
   lstMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(lstMode)
   
   cmdFindBorrow.Enabled = False
   cmdCalen.Enabled = False
   mskOrg.Enabled = False
   cmdFind.Enabled = False
   mMultiSelectF128 = False

   Call FillData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   mLockUIForEvent = False
   Exit Sub
ErrHandle:
   mLockUIForEvent = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   Dim iDel As Integer
   
   If Not ValidateDetail(VALIDATE_INSERT) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.C_COUNT) As String
   
   pData(COL.C_PAYEE) = mF128Payee
   
   Select Case mF128DocReqType
      Case gDOC_REQ_TYPE_A1
         pData(COL.C_F128_ID) = mF128_ID
      Case gDOC_REQ_TYPE_E6
         pData(COL.C_E6_F128_ID) = mF128_ID
      Case gDOC_REQ_TYPE_E10
         pData(COL.C_E10_F128_ID) = mF128_ID
      Case gDOC_REQ_TYPE_E11
         pData(COL.C_E11_F128_1_ID) = mF128_ID
   End Select
   
   pData(COL.C_DOC_NO) = mF128DocNo
   pData(COL.C_DOC_DATE) = ThaiDate(mF128DocDate)
   pData(COL.C_PAYEE) = mF128Payee
   pData(COL.C_MAP_ACC_CODE) = mF128MapAccCode
   pData(COL.C_TOTAL_AMT) = Format_Number(mF128TotalAmount)
   pData(COL.C_REQ_TYPE) = mF128DocReqType
   pData(COL.C_DEBIT_ID) = mF128DebitID
   pData(COL.C_DEBIT_DATE) = mF128DebitDate
   pData(COL.C_PAY_PERIOD_NO) = mF128PayPeriodNo
   pData(COL.C_BUDGET_YEAR) = mF128BudgetYear

   If Not mCArrayDel Is Nothing Then
      iDel = mCArrayDel.FindPattern(COL.C_DEBIT_ID, mF128DebitID)
      If iDel > 0 Then
           mCArrayDel.Remove (iDel)
      End If
   End If

   mCArray.Add pData
   mCGridEX.Rebind
   grdData.row = grdData.Rowcount
      
   Call SumTotalAmount
   
   If lstMode = Add Then
      Call ClearDetailField
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSaveDetail_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS109s
Dim sOrgCode As String
Dim i As Long
Set frm = New frmACCS109s

   Load frm
   
   mLockUIForEvent = True
   
   frm.P_ORG_FULL_CODE = mskOrg.text
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mPV_ID = frm.g_PV_ID
      If Not LoadGetPV Then
         Call ClearField
         iMode = Initial
         
         GoTo BEFORE_EXIT
      End If
      
      iMode = Ready
      If op1.value Then Call SumTotalAmount
      cmdFindBorrow.Enabled = False
   End If
   
   Unload frm
      
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   mLockUIForEvent = False
   Exit Sub
ErrHandle:
   mLockUIForEvent = False
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
Dim gRow As Long

   If grdData.row = 0 Then GoTo BEFORE_EXIT
   gRow = grdData.row

   If mCArray(gRow, COL.C_E10_F128_ID) <> "" Then
      mF128_ID = mCArray(gRow, COL.C_E10_F128_ID)
   ElseIf mCArray(gRow, COL.C_E6_F128_ID) <> "" Then
      mF128_ID = mCArray(gRow, COL.C_E6_F128_ID)
   ElseIf mCArray(gRow, COL.C_F128_ID) <> "" Then
      mF128_ID = mCArray(gRow, COL.C_F128_ID)
   ElseIf mCArray(gRow, COL.C_E11_F128_1_ID) <> "" Then
      mF128_ID = mCArray(gRow, COL.C_E11_F128_1_ID)
   End If
   
   mF128Payee = mCArray(gRow, COL.C_PAYEE)
   mF128MapAccCode = mCArray(gRow, COL.C_MAP_ACC_CODE)
   mF128DocReqType = mCArray(gRow, COL.C_REQ_TYPE)
   mF128DocNo = mCArray(gRow, COL.C_DOC_NO)
   mF128TotalAmount = mCArray(gRow, COL.C_TOTAL_AMT)
   mF128DocDate = mCArray(gRow, COL.C_DOC_DATE)
   
   mF128DebitID = mCArray(gRow, COL.C_DEBIT_ID)
   mF128BudgetYear = mCArray(gRow, COL.C_BUDGET_YEAR)

   txtF128.text = mCArray(gRow, COL.C_DOC_NO)
   
   If mCArray(gRow, COL.C_DOC_DATE) <> "" Then
      txtDateDetail.text = mCArray(gRow, COL.C_DOC_DATE)
      txtDebitDate.text = ThaiDate(mCArray(gRow, COL.C_DEBIT_DATE))
   End If
   
   txtAmountDetail.text = mCArray(gRow, COL.C_TOTAL_AMT)
   txtF128_PAYEE.text = mCArray(gRow, COL.C_PAYEE)
   txtMapAccCode.text = mCArray(gRow, COL.C_MAP_ACC_CODE)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS142
Dim sOrgCode As String
   Set frm = New frmACCS142
   
   frm.g_Org_ID = mClsOrg.ORG_ID
   Load frm
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      'txtSupplierCode.text = frm.P_SUPPLIER_CODE
      'txtSupplierCode.Tag = frm.P_SUPPLIER_ID
      txtPayee4.text = frm.P_SUPPLIER_NAME
      txtSupplierCode.text = frm.P_SUPPLIER_CODE
      s_SUPPLIER_ID = frm.P_SUPPLIER_ID
      mLock.UnlockUI
   End If
   
   Unload frm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSupplier_Click", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdPVEstD_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   txtAccCode.text = mCArrayEst(grdPVEstD.row, COL_EST.C_ACC_CODE)
   txtAccName.text = mCArrayEst(grdPVEstD.row, COL_EST.C_ACC_NAME)
   txtExpenseName.text = mCArrayEst(grdPVEstD.row, COL_EST.C_EXPENSE_NAME)
   txtExpBudgetType.text = mCArrayEst(grdPVEstD.row, COL_EST.C_BUDGET_TYPE)
   txtDebitAmt.text = mCArrayEst(grdPVEstD.row, COL_EST.C_DEBIT_AMT)
   txtVatRate.text = mCArrayEst(grdPVEstD.row, COL_EST.C_VAT_RATE)
   txtUseAmt.text = mCArrayEst(grdPVEstD.row, COL_EST.C_USE_AMT)
   txtVatAmt.text = mCArrayEst(grdPVEstD.row, COL_EST.C_VAT_AMT)
   txtNoVatAmt.text = Format_Number(Unformat_Money(txtUseAmt.text) - Unformat_Money(txtVatAmt.text))
   txtIncludeVatAmt.text = txtUseAmt.text
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdPVEstD_RowColChange")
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName.text = ""
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call ClearBorrow(False)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG) Then
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
      Else
         mClsOrg.ORG_ID = ""
         mskOrg.text = gConstOrgFormat
      End If
   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ListBorrow() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData

   ListBorrow = False

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO_FROM", txtBorrowNO.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO_TO", txtBorrowNO.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_STATUS", BORROW_STATUS_COMPLETE_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", FLAG_N) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_LstBorrow", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      Call GetResMsg(0, GetMsg(No_Data_Found, lblNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mBorrowID = ""
      GoTo BEFORE_EXIT
   End If
   
   mBorrowID = GetParam(SASDGetValue(gSaSc, lngSout, "BORROW_ID"), 1, False)
   
   ListBorrow = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListBorrow")
   Err.Raise gErrhandler.LastErrNo, "ListBorrow", gErrhandler.LastErrMsg
End Function

Private Function GetBorrowDetail() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long

GetBorrowDetail = False

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", mBorrowID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_GetPreparePV", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
      
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   txtPayee2_1.text = SASDGetValue(gSaSc, lngSout, "PAYEE1")
   txtPayee2_2.text = SASDGetValue(gSaSc, lngSout, "PAYEE2")
   
   txtAmount1.text = SASDGetValue(gSaSc, lngSout, "PAY_AMT1")
   txtAmount2.text = SASDGetValue(gSaSc, lngSout, "PAYAMT2")
   
   txtTotalAmount.text = SASDGetValue(gSaSc, lngSout, "TOTAL_AMT")
   
   If iMode = Add Or iMode = edit Then
        If CDbl(UnFormat_Number(txtAmount2.text)) > 0 Then
            txtPayee2_2.Enabled = True
        Else
            txtPayee2_2.Enabled = False
        End If
   End If

GetBorrowDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBorrowDetail")
   Err.Raise gErrhandler.LastErrNo, "GetBorrowDetail", gErrhandler.LastErrMsg
End Function

Private Function LoadGetPV() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim i As Long
Dim cls As clsPipeData
Dim strBorrowId As String


   LoadGetPV = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PV_ID", mPV_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_GetPV", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   mPV_ID = SASDGetValue(gSaSc, rcode, "PV_ID")
   mClsOrg.ORG_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   
   mskOrg.text = Format_Org(SASDGetValue(gSaSc, rcode, "ORG_FULLCODE"))
   txtOrgName.text = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   
   mPVNo = SASDGetValue(gSaSc, rcode, "PV_NO")
   mPVDate = SASDGetValue(gSaSc, rcode, "PV_DATE")
   
   txtPV.text = mPVNo
   mskDate.text = ThaiDate(mPVDate)
   
   mOpType = SASDGetValue(gSaSc, rcode, "TYPE")
   mRemark = SASDGetValue(gSaSc, rcode, "REMARK")
   strBorrowId = SASDGetValue(gSaSc, rcode, "BORROW_ID")
   mBorrowDocNo = SASDGetValue(gSaSc, rcode, "BORROW_DOC_NO")
   mPayee1 = SASDGetValue(gSaSc, rcode, "PAYEE1")
   sPayAmt1 = SASDGetValue(gSaSc, rcode, "PAY_AMT1")
   mPayee2 = SASDGetValue(gSaSc, rcode, "PAYEE2")
   mPayAmt2 = SASDGetValue(gSaSc, rcode, "PAY_AMT2")
   mTotalAmt = SASDGetValue(gSaSc, rcode, "TOTAL_AMT_H")
   mDocStatus = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   mPVEstimateFlag = SASDGetValue(gSaSc, rcode, "PV_ESTIMATE_FLAG")
   mPVEstimateStatus = SASDGetValue(gSaSc, rcode, "PV_ESTIMATE_STATUS")
   s_SUPPLIER_ID = SASDGetValue(gSaSc, rcode, "SUPPLIER_ID")
   mSupplierCode = SASDGetValue(gSaSc, rcode, "SUPPLIER_CODE")
   mWageMonth = SASDGetValue(gSaSc, rcode, "WAGE_MONTH")
   mWageYear = SASDGetValue(gSaSc, rcode, "WAGE_YEAR")
   pPayeeType = SASDGetValue(gSaSc, rcode, "PAYEE_TYPE")
      
   If mOpType = "4" And mPVEstimateFlag = "N" Then
        mVatRate4 = SASDGetValue(gSaSc, rcode, "VAT_RATE")
        mVatAmt4 = SASDGetValue(gSaSc, rcode, "VAT_AMT")
        mAmtNoVat = SASDGetValue(gSaSc, rcode, "TOTAL_AMT_NOVAT")
   End If

   If mOpType = "1" Then
      op1.value = True
      
      txtRemarkF128.text = mRemark
      txtTotal.text = Format_Number(mTotalAmt)
      
      Rowcount = val(SASDGetValue(gSaSc, rcode, "DETAIL_COUNT"))

      Set cls = New clsPipeData
      Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
      Call cls.SetValue(COL.C_NO, "NO")
      Call cls.SetValue(COL.C_F128_ID, "F128_ID")
      Call cls.SetValue(COL.C_E6_F128_ID, "E6_F128_ID")
      Call cls.SetValue(COL.C_E10_F128_ID, "E10_F128_ID")
      Call cls.SetValue(COL.C_E11_F128_1_ID, "E11_F128_1_ID")
      Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
      Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
      Call cls.SetValue(COL.C_PAYEE, "SUPPLIER_NAME")
      Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
      
      Call cls.SetValue(COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
      Call cls.SetValue(COL.C_DEBIT_ID, "DEBIT_ID")
      Call cls.SetValue(COL.C_DEBIT_DATE, "DEBIT_DATE")
      Call cls.SetValue(COL.C_DEBIT_AMT, "DEBIT_AMT")
      Call cls.SetValue(COL.C_MAP_ACC_CODE, "MAP_ACC_CODE")
      Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
      
      mCArray.Clear
      
      ReDim pData(COL.C_COUNT) As String
      For i = 0 To Rowcount - 1
      
         pData(COL.C_NO) = cls.GetValue(COL.C_NO)
         pData(COL.C_F128_ID) = cls.GetValue(COL.C_F128_ID)
         pData(COL.C_E6_F128_ID) = cls.GetValue(COL.C_E6_F128_ID)
         pData(COL.C_E10_F128_ID) = cls.GetValue(COL.C_E10_F128_ID)
         pData(COL.C_E11_F128_1_ID) = cls.GetValue(COL.C_E11_F128_1_ID)
         
         pData(COL.C_PAY_PERIOD_NO) = cls.GetValue(COL.C_PAY_PERIOD_NO)
         pData(COL.C_DEBIT_ID) = cls.GetValue(COL.C_DEBIT_ID)
         pData(COL.C_DEBIT_DATE) = cls.GetValue(COL.C_DEBIT_DATE)
         pData(COL.C_DEBIT_AMT) = Format_Number(cls.GetValue(COL.C_DEBIT_AMT))
         
         If pData(COL.C_F128_ID) <> "" Then
            pData(COL.C_REQ_TYPE) = gDOC_REQ_TYPE_A1
         ElseIf pData(COL.C_E6_F128_ID) <> "" Then
            pData(COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E6
         ElseIf pData(COL.C_E10_F128_ID) <> "" Then
            pData(COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E10
         ElseIf pData(COL.C_E11_F128_1_ID) <> "" Then
            pData(COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E11
         End If
         
         pData(COL.C_DOC_NO) = FormatDocNoWithPayPeriodNo(cls.GetValue(COL.C_DOC_NO), pData(COL.C_PAY_PERIOD_NO))
         
         pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
         pData(COL.C_PAYEE) = cls.GetValue(COL.C_PAYEE)
         pData(COL.C_TOTAL_AMT) = Format_Number(cls.GetValue(COL.C_TOTAL_AMT))
         
         pData(COL.C_TOTAL_AMT) = pData(COL.C_DEBIT_AMT)
         pData(COL.C_MAP_ACC_CODE) = cls.GetValue(COL.C_MAP_ACC_CODE)
         pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)

         mCArray.Add pData
      Next i
      mCGridEX.Rebind
      
      Call FillData
   ElseIf mOpType = "2" Then
      op2.value = True
      txtBorrowNO.text = mBorrowDocNo
      mBorrowID = strBorrowId
      txtDetail.text = mRemark
      txtPayee2_1.text = mPayee1
      txtPayee2_2.text = mPayee2
      txtAmount1.text = Format_Number(sPayAmt1)
      txtAmount2.text = Format_Number(mPayAmt2)
      txtTotalAmount.text = Format_Number(mTotalAmt)
      
   ElseIf mOpType = "3" Then
      op3.value = True
      If mWageMonth <> "" Then
         cboMonthOpt3.listindex = FindComboIndexByValue(cboMonthOpt3, LongMonthTH(CInt(mWageMonth)))
      Else
         cboMonthOpt3.listindex = -1
      End If
      txtYearOpt3.text = mWageYear
   ElseIf mOpType = "4" Then
      op4.value = False 'เพื่อให้เข้า op4.onClick() 13/02/2562
      op4.value = True
      chkPVEstimateFlag.Enabled = IIf(gUser.ORG_CENTER = "Y", op4.Enabled, False)
      chkPVEstimateFlag.value = IIf(mPVEstimateFlag = "Y", CHK_TRUE, CHK_FALSE)
      
      If Not CBool(chkPVEstimateFlag.value) Then
         txtVatRate4.text = mVatRate4
         txtSumVat.text = mVatAmt4
         txtNoVat.text = mAmtNoVat
      End If
      
      If mPVEstimateStatus <> "N" Then
         initGridEst
         fraPVEstimate.Visible = True
         fraPVEstimate.Enabled = True
         cmdSupplier.Enabled = False
         Call ListPVEstimateD
      Else
         fraPVEstimate.Visible = False
         fraPVEstimate.Enabled = False
      End If
   End If
   If mOpType = "3" Or mOpType = "4" Then
      txtDetail4.text = mRemark
      txtPayee4.text = mPayee1
      txtSupplierCode.text = mSupplierCode
      txtAmout4.text = Format_Number(mTotalAmt)
      
      If pPayeeType = "O" Then
            optOutPay.value = True
            optInPay.value = False
      ElseIf pPayeeType = "I" Then
            optOutPay.value = False
            optInPay.value = True
      End If
   End If
   
   txtPV.text = mPVNo
   mskDate.text = ThaiDate(mPVDate)
   txtCreateUser.text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   If pPayeeType = "" Then fraPayeeType.Visible = False
   
   LoadGetPV = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ListPVEstimateD() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim i As Long
Dim cls As clsPipeData
Dim pData() As String
   ListPVEstimateD = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PV_ID", mPV_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_LstPVEstimateD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   
    Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL_EST.C_COUNT, rcode)
   Call cls.SetValue(COL_EST.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL_EST.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL_EST.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL_EST.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL_EST.C_EXPENSE_NAME, "EXP_NAME")
   Call cls.SetValue(COL_EST.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL_EST.C_DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL_EST.C_USE_AMT, "USE_AMT")
   Call cls.SetValue(COL_EST.C_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COL_EST.C_VAT_RATE, "VAT_RATE")
   Call cls.SetValue(COL_EST.C_DEBIT_D_ID, "DEBIT_D_ID")
   Call cls.SetValue(COL_EST.C_DEBIT_ID, "DEBIT_ID")
   Call cls.SetValue(COL_EST.C_BUDGET_YEAR, "BUDGET_YEAR")
   mCArrayEst.Clear
   
   ReDim pData(COL_EST.C_COUNT) As String
   For i = 0 To Rowcount - 1
   
      pData(COL_EST.C_ACC_ID) = cls.GetValue(COL_EST.C_ACC_ID)
      pData(COL_EST.C_EXP_ID) = cls.GetValue(COL_EST.C_EXP_ID)
      pData(COL_EST.C_ACC_CODE) = cls.GetValue(COL_EST.C_ACC_CODE)
      pData(COL_EST.C_ACC_NAME) = cls.GetValue(COL_EST.C_ACC_NAME)
      pData(COL_EST.C_EXPENSE_NAME) = cls.GetValue(COL_EST.C_EXPENSE_NAME)
      pData(COL_EST.C_BUDGET_TYPE) = cls.GetValue(COL_EST.C_BUDGET_TYPE)
      pData(COL_EST.C_DEBIT_AMT) = Format_Number(cls.GetValue(COL_EST.C_DEBIT_AMT))
      pData(COL_EST.C_USE_AMT) = Format_Number(cls.GetValue(COL_EST.C_USE_AMT))
      pData(COL_EST.C_VAT_RATE) = Format_Number(cls.GetValue(COL_EST.C_VAT_RATE), 0)
      pData(COL_EST.C_VAT_AMT) = Format_Number(cls.GetValue(COL_EST.C_VAT_AMT))
      pData(COL_EST.C_DEBIT_D_ID) = cls.GetValue(COL_EST.C_DEBIT_D_ID)
      pData(COL_EST.C_DEBIT_ID) = cls.GetValue(COL_EST.C_DEBIT_ID)
      pData(COL_EST.C_BUDGET_YEAR) = cls.GetValue(COL_EST.C_BUDGET_YEAR)
      
      mCArrayEst.Add pData
   Next i
   mCGridExEst.Rebind
   
   ListPVEstimateD = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ListPVEstimateD")
   Err.Raise gErrhandler.LastErrNo, "ListPVEstimateD", gErrhandler.LastErrMsg
End Function


Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim sTemp As String
Dim sPayeeType As String

Dim miDebitID As String
Dim miPayPeriodNo As String
   
   InsertData = False

   pSASD = gSaSc.SASDAlloc
     
   mPVEstimateFlag = "N"
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_NO", Trim$(txtPV.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_DATE", DateDMY2YMD(mskDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BG_YEAR", modUtil.GetBudgetYear(mskDate.text)) Then GoTo BEFORE_EXIT
   
   If op1.value Then
      If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtTotal.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtRemarkF128.text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", "O") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT1", UnFormat_Number(txtTotal.text)) Then GoTo BEFORE_EXIT
      
      For i = 1 To mCArray.ItemCount
         
         miDebitID = mCArray(i, COL.C_DEBIT_ID)
         miPayPeriodNo = mCArray(i, COL.C_PAY_PERIOD_NO)
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "DEBIT_ID", miDebitID, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_PERIOD_NO", miPayPeriodNo, i - 1) Then GoTo BEFORE_EXIT

         If Not SASDAddVar(gSaSc, pSASD, "PAYEE1", mCArray(i + 1, COL.C_PAYEE)) Then GoTo BEFORE_EXIT
         
         If mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_A1 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "F128_ID", mCArray(i, COL.C_F128_ID), i - 1) Then GoTo BEFORE_EXIT
         ElseIf mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E6 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "E6_F128_ID", mCArray(i, COL.C_E6_F128_ID), i - 1) Then GoTo BEFORE_EXIT
         ElseIf mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E10 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "E10_F128_ID", mCArray(i, COL.C_E10_F128_ID), i - 1) Then GoTo BEFORE_EXIT
         ElseIf mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E11 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "E11_F128_1_ID", mCArray(i, COL.C_E11_F128_1_ID), i - 1) Then GoTo BEFORE_EXIT
         End If
      Next i
   
   ElseIf op2.value Then
      If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP2) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtDetail.text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BORROW_ID", mBorrowID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE1", Trim$(txtPayee2_1.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE2", Trim$(txtPayee2_2.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT1", UnFormat_Number(txtAmount1.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT2", UnFormat_Number(txtAmount2.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtTotalAmount.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", "I") Then GoTo BEFORE_EXIT
   
   ElseIf op3.value Or op4.value Then
      If op3.value Then
         If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP3) Then GoTo BEFORE_EXIT
         sTemp = ""
         Call GetIndexOfCboMonth(cboMonthOpt3, sTemp)
         If Not SASDAddVar(gSaSc, pSASD, "WAGE_MONTH", sTemp) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "WAGE_YEAR", txtYearOpt3.text) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", "I") Then GoTo BEFORE_EXIT
         
      ElseIf op4.value Then
         If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP4) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", s_SUPPLIER_ID) Then GoTo BEFORE_EXIT
         
         mPVEstimateFlag = IIf(chkPVEstimateFlag.value = CHK_TRUE, "Y", "N")
         If chkPVEstimateFlag.value = CHK_FALSE Then
            If Not (Trim(txtVatRate4.text) = "") Then
                If Not SASDAddVar(gSaSc, pSASD, "VAT_RATE", UnFormat_Number(txtVatRate4.text, 0)) Then GoTo BEFORE_EXIT
            End If
            If Not (Trim(txtSumVat.text) = "") Then
                If Not SASDAddVar(gSaSc, pSASD, "VAT_AMT", UnFormat_Number(txtSumVat.text)) Then GoTo BEFORE_EXIT
            End If
            If Not (Trim(txtNoVat.text) = "") Then
                If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_NOVAT", UnFormat_Number(txtNoVat.text)) Then GoTo BEFORE_EXIT
            End If
         End If
         If optOutPay.value = True Then
            sPayeeType = "O"
        Else
            sPayeeType = "I"
        End If
        If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", sPayeeType) Then GoTo BEFORE_EXIT
      End If
                  
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtDetail4.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE1", Trim$(txtPayee4.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT1", UnFormat_Number(txtAmout4.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtAmout4.text)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "PV_ESTIMATE_FLAG", mPVEstimateFlag) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdData.Rowcount) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_InsPV", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mPV_ID = SASDGetValue(gSaSc, rcode, "PV_ID")
   
   txtCreateUser.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_USER"))
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_USER"))
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim estimateCount As Long
Dim sTemp As String
Dim sPayeeType As String

Dim miDebitID As String
Dim miPayPeriodNo As String

   UpdateData = False

   pSASD = gSaSc.SASDAlloc
     
   mPVEstimateFlag = "N"
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_ID", mPV_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_NO", Trim$(txtPV.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_DATE", DateDMY2YMD(mskDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BG_YEAR", modUtil.GetBudgetYear(mskDate.text)) Then GoTo BEFORE_EXIT
   
   If op1.value Then
   
      If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtTotal.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemarkF128.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT1", UnFormat_Number(txtTotal.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", "O") Then GoTo BEFORE_EXIT
      
      For i = 1 To mCArray.ItemCount
         miDebitID = mCArray(i, COL.C_DEBIT_ID)
         miPayPeriodNo = mCArray(i, COL.C_PAY_PERIOD_NO)
         
         If Not SASDAddVar_Array(gSaSc, pSASD, "DEBIT_ID", miDebitID, i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_PERIOD_NO", miPayPeriodNo, i - 1) Then GoTo BEFORE_EXIT
         
         If Not SASDAddVar(gSaSc, pSASD, "PAYEE1", mCArray(i + 1, COL.C_PAYEE)) Then GoTo BEFORE_EXIT
         
         If mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_A1 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "F128_ID", mCArray(i, COL.C_F128_ID), i - 1) Then GoTo BEFORE_EXIT
         ElseIf mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E6 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "E6_F128_ID", mCArray(i, COL.C_E6_F128_ID), i - 1) Then GoTo BEFORE_EXIT
         ElseIf mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E10 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "E10_F128_ID", mCArray(i, COL.C_E10_F128_ID), i - 1) Then GoTo BEFORE_EXIT
         ElseIf mCArray(i, COL.C_REQ_TYPE) = gDOC_REQ_TYPE_E11 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "E11_F128_1_ID", mCArray(i, COL.C_E11_F128_1_ID), i - 1) Then GoTo BEFORE_EXIT
         End If
      Next i

   ElseIf op2.value Then
      
      If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP2) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtDetail.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "BORROW_ID", mBorrowID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE1", Trim$(txtPayee2_1.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE2", Trim$(txtPayee2_2.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT1", UnFormat_Number(txtAmount1.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT2", UnFormat_Number(txtAmount2.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtTotalAmount.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", "I") Then GoTo BEFORE_EXIT
   
   ElseIf op3.value Or op4.value Then
   
      If op3.value Then
         
         If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP3) Then GoTo BEFORE_EXIT
         sTemp = ""
         Call GetIndexOfCboMonth(cboMonthOpt3, sTemp)
         If Not SASDAddVar(gSaSc, pSASD, "WAGE_MONTH", sTemp) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "WAGE_YEAR", txtYearOpt3.text) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", "I") Then GoTo BEFORE_EXIT
         
      ElseIf op4.value Then
         
         If optOutPay.value = True Then
               sPayeeType = "O"
         Else
               sPayeeType = "I"
         End If
         If Not SASDAddVar(gSaSc, pSASD, "PAYEE_TYPE", sPayeeType) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "TYPE", PV_TYPE_OP4) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", s_SUPPLIER_ID) Then GoTo BEFORE_EXIT
         
         mPVEstimateFlag = IIf(chkPVEstimateFlag.value = CHK_TRUE, "Y", "N")
         
         If chkPVEstimateFlag.value = CHK_TRUE Then
            estimateCount = 0
            If mPVEstimateStatus <> "N" Then
               For i = 1 To mCArrayEst.ItemCount
                  If ToDbl(mCArrayEst(i, COL_EST.C_USE_AMT)) > 0 Then
                     estimateCount = estimateCount + 1
                     If Not SASDAddVar_Array(gSaSc, pSASD, "DEBIT_D_ID", mCArrayEst(i, COL_EST.C_DEBIT_D_ID), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "DEBIT_ID", mCArrayEst(i, COL_EST.C_DEBIT_ID), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", mCArrayEst(i, COL_EST.C_BUDGET_YEAR), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_ID", mCArrayEst(i, COL_EST.C_ACC_ID), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", mCArrayEst(i, COL_EST.C_EXP_ID), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "DEBIT_AMT", Unformat_Money(mCArrayEst(i, COL_EST.C_DEBIT_AMT)), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "USE_AMT", Unformat_Money(mCArrayEst(i, COL_EST.C_USE_AMT)), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_AMT", Unformat_Money(mCArrayEst(i, COL_EST.C_VAT_AMT)), estimateCount - 1) Then GoTo BEFORE_EXIT
                     If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_RATE", UnFormat_Number(mCArrayEst(i, COL_EST.C_VAT_RATE), 0), estimateCount - 1) Then GoTo BEFORE_EXIT
                  End If
               Next i
            End If
            If Not SASDAddVar(gSaSc, pSASD, "ESTIMATE_COUNT", estimateCount) Then GoTo BEFORE_EXIT
         Else
            If Not (Trim(txtVatRate4.text) = "") Then
                If Not SASDAddVar(gSaSc, pSASD, "VAT_RATE", UnFormat_Number(txtVatRate4.text, 0)) Then GoTo BEFORE_EXIT
            End If
            If Not (Trim(txtSumVat.text) = "") Then
                If Not SASDAddVar(gSaSc, pSASD, "VAT_AMT", UnFormat_Number(txtSumVat.text)) Then GoTo BEFORE_EXIT
            End If
            If Not (Trim(txtNoVat.text) = "") Then
                If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT_NOVAT", UnFormat_Number(txtNoVat.text)) Then GoTo BEFORE_EXIT
            End If
         End If
         
      End If
           
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", txtDetail4.text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAYEE1", Trim$(txtPayee4.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PAY_AMT1", UnFormat_Number(txtAmout4.text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", UnFormat_Number(txtAmout4.text)) Then GoTo BEFORE_EXIT
            
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "PV_ESTIMATE_FLAG", mPVEstimateFlag) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdData.Rowcount) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_UpdPV", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   txtUpdateUser.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_USER"))
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim cls As clsPipeData
   DeleteData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_ID", mPV_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A1_DelPV", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArrayDel = New CgrdArray
   Me.tag = SCREEN_ID

   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdSave.tag = SERVICE_CODE_SAVE
   cmdEstimate.tag = "ESTIMATE"

   mCollectP128 = CheckHavePermission(SCREEN_ID, "COLLECT_P128")

   mClsOrg.ORG_FULLCODE = Format_Org(gUser.ORG_FULLCODE)
   mskOrg.text = mClsOrg.ORG_FULLCODE
   mClsOrg.Org_Name = gUser.Org_Name
   txtOrgName.text = mClsOrg.Org_Name
   mClsOrg.ORG_ID = gUser.ORG_ID
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   Call LoadP2PicCalen(cmdCalen)
   Call LoadComboMonth(cboMonthOpt3)

   Call DisableField(True, False, False)
   
   iMode = Initial
   lstMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(lstMode)

   op1.value = True
   fraF128.Visible = True
   fraBorrow.Visible = False
   fraOther.Visible = False
   fraPVEstimate.Visible = False
   fraF128.Enabled = True
   fraBorrow.Enabled = False
   fraOther.Enabled = False
   fraPVEstimate.Enabled = False
   cmdFindBorrow.Enabled = False
   cmdFind.Enabled = False
   mskOrg.Enabled = False
   txtOrgName.Enabled = False
   cmdCalen.Enabled = False
   chkPVEstimateFlag.Visible = False
   chkPVEstimateFlag.Enabled = False
   fraOpt3.Visible = False
   optOutPay.value = True
   fraPayeeType.Visible = False

   mMultiSelectF128 = False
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

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

Dim blnShowForDebug As Boolean

   blnShowForDebug = False

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DEBIT_ID", 1, jgexAlignRight, , , blnShowForDebug)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PP_NO", 1, jgexAlignRight, , , blnShowForDebug)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขาย", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "NO", 1, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_TYPE", 1, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "A1128", 1, jgexAlignRight, , , blnShowForDebug)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E6128", 1, jgexAlignRight, , , blnShowForDebug)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E10128", 1, jgexAlignRight, , , blnShowForDebug)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "E111281", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAP_ACC_CODE", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 20 ' + 3
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.C_COUNT)
   Call mCArrayDel.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub initGridEst()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridExEst = New CGridEX
Set mCArrayEst = New CgrdArray

   Call Grid_Init_Default(grdPVEstD, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบประมาณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประมาณการ", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ต้องจ่าย", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ภาษีมูลค่าเพิ่ม", 1, jgexAlignRight)
   
   m_TotalWidth = 12 ' + 3
   Call CrateGrid(grdPVEstD, m_GXColumns, m_TotalWidth, 300)
   Call mCArrayEst.init(COL_EST.C_COUNT)
   Call mCGridExEst.InitObject(grdPVEstD, mCArrayEst, , False)
   
   
   mCGridExEst.AutoSortColumn = False
   mCGridExEst.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGridEst")
   Err.Raise gErrhandler.LastErrNo, "initGridEst", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS109 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetFocusFirstTabIndex()
On Error GoTo ErrHandle

   mLock.UnlockUI
   If mskOrg.Visible And mskOrg.Enabled Then
      mskOrg.SetFocus
   Else
      If txtPV.Visible And txtPV.Enabled Then
         txtPV.SetFocus
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusFirstTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetFocusFirstTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub op1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectOp1(False)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "op1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub op2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   fraF128.Visible = False
   fraBorrow.Visible = True
   fraOther.Visible = False
   fraF128.Enabled = False
   fraBorrow.Enabled = True
   fraOther.Enabled = False
   
   fraPVEstimate.Visible = False
   fraPVEstimate.Enabled = False
   chkPVEstimateFlag.Visible = False
   
   cmdSupplier.Visible = False
   cmdSupplier.Enabled = False
   txtPayee4.Enabled = True
   txtSupplierCode.Enabled = False
   
   fraOpt3.Visible = False
   fraPayeeType.Visible = False
   
   Call ClearField(, False)
   SetFocusFirstTabIndex
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "op2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub op3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   fraF128.Visible = False
   fraBorrow.Visible = False
   fraOther.Visible = True
   fraF128.Enabled = False
   fraBorrow.Enabled = False
   fraOther.Enabled = True
   fraPVEstimate.Visible = False
   fraPVEstimate.Enabled = False
   chkPVEstimateFlag.Visible = False
   
   txtVatRate4.Visible = False
   txtNoVat.Visible = False
   txtSumVat.Visible = False
   cmdSupplier.Visible = False
   cmdSupplier.Enabled = False
   txtPayee4.Enabled = True
   txtSupplierCode.Enabled = False
   Label8.Visible = False
   Label9.Visible = False
   Label10.Visible = False
   Label11.Visible = False
   
   fraOpt3.Visible = True
   fraPayeeType.Visible = False
   
   Call ClearField(, False)
   SetFocusFirstTabIndex
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "op3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub op4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   fraF128.Visible = False
   fraBorrow.Visible = False
   fraOther.Visible = True
   fraF128.Enabled = False
   fraBorrow.Enabled = False
   fraOther.Enabled = True
   
   chkPVEstimateFlag.Visible = True
   chkPVEstimateFlag.Enabled = IIf(gUser.ORG_CENTER = "Y", True, False) 'cBoolTag(cmdEdit.tag)
   cmdSupplier.Visible = True '(chkPVEstimateFlag.value = CHK_TRUE)
   cmdSupplier.Enabled = True '(chkPVEstimateFlag.value = CHK_TRUE)
   txtPayee4.Enabled = (chkPVEstimateFlag.value = CHK_FALSE)
   txtSupplierCode.Enabled = False
   
   txtVatRate4.Visible = True
   txtNoVat.Visible = True
   txtSumVat.Visible = True
   Label8.Visible = True
   Label9.Visible = True
   Label10.Visible = True
   Label11.Visible = True
   
   fraOpt3.Visible = False
   If gUser.ORG_CENTER = "N" Then
        optOutPay.value = False
        optInPay.value = True
        fraPayeeType.Visible = True 'เปลี่ยนเป็น true 13/02/2562
   Else
        fraPayeeType.Visible = True
   End If
   
   Call ClearField(, False)
   SetFocusFirstTabIndex
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "op4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetEnabledDocType(bEnabled As Boolean)
On Error GoTo ErrHandle

   op1.Enabled = bEnabled
   op2.Enabled = bEnabled
   op3.Enabled = bEnabled
   op4.Enabled = bEnabled
   chkPVEstimateFlag.Enabled = IIf(gUser.ORG_CENTER = "Y", op4.Enabled, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabledDocType")
   Err.Raise gErrhandler.LastErrNo, "SetEnabledDocType", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   fraOther.Top = fraF128.Top
   fraBorrow.Top = fraF128.Top
   fraPVEstimate.Top = fraOther.Top + fraOther.Height

   'Header
   Call SetCtrlProperty(mskOrg, i)
   Call SetCtrlProperty(cmdFind, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetSmartTextBoxProperty(txtPV, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdCalen, i)
   
   'Doc Type
   Call SetCtrlProperty(op1, i)
   Call SetCtrlProperty(op2, i)
   Call SetCtrlProperty(op3, i)
   Call SetCtrlProperty(op4, i)
   Call SetCtrlProperty(cboMonthOpt3, i)
   Call SetCtrlProperty(txtYearOpt3, i)
   Call SetCtrlProperty(chkPVEstimateFlag, i)
   
   'F128 Zone
   Call SetSmartTextBoxProperty(txtRemarkF128, i, , , gMaxLengthRemark250)
   Call SetCtrlProperty(grdData, i)
   
   Call SetSmartTextBoxProperty(txtTotal, i, True)
   
   Call SetSmartTextBoxProperty(txtF128, i, True)
   Call SetCtrlProperty(cmdFindF128, i)
   
   Call SetSmartTextBoxProperty(txtDateDetail, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtDebitDate, i, True, , , Align_Center)
   
   Call SetSmartTextBoxProperty(txtF128_PAYEE, i, True)
   Call SetSmartTextBoxProperty(txtAmountDetail, i, True)
   
   Call SetCtrlProperty(cmdAddDetail, i)
   Call SetCtrlProperty(cmdDeleteDetail, i)
   Call SetCtrlProperty(cmdSaveDetail, i)
   Call SetCtrlProperty(cmdCancelDetail, i)
   
   'Borrow
   Call SetSmartTextBoxProperty(txtBorrowNO, i, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdFindBorrow, i)
   
   Call SetSmartTextBoxProperty(txtDetail, i, , , gMaxLengthRemark250)
   
   Call SetSmartTextBoxProperty(txtPayee2_1, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtAmount1, i, True, eCurrency)
   
   Call SetSmartTextBoxProperty(txtPayee2_2, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtAmount2, i, True, eCurrency)
   
   Call SetSmartTextBoxProperty(txtTotalAmount, i, True, eCurrency)
   
   '4
   Call SetSmartTextBoxProperty(txtDetail4, i, , , gMaxLengthRemark250)
'   Call SetSmartTextBoxProperty(txtSupplierCode, i, , , , Align_Center)
   Call SetSmartTextBoxProperty(txtPayee4, i, , , gMaxLengthName)
   Call SetCtrlProperty(cmdSupplier, i)
   Call SetSmartTextBoxProperty(txtAmout4, i, , eCurrency)
   Call SetCtrlProperty(txtVatRate4, i)
   Call SetCtrlProperty(txtSumVat, i)
   
   'fraEstimate
   Call SetSmartTextBoxProperty(txtAccCode, i, , , 10)
   'Call SetCtrlProperty(cmdAccCode, i)
   Call SetSmartTextBoxProperty(txtUseAmt, i, True, eCurrency)
   Call SetCtrlProperty(cmdEditEstimateD, i)
   
   'Main Button Zone
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case (Mode)
      Case Initial:
      
         Call SetEnabledDocType(False)
         
         'Header
         txtPV.Enabled = False
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         
         'F128 Zone
'         cmdFindF128.Enabled = False
         txtPV.Enabled = False
         txtRemarkF128.Enabled = False
         grdData.Enabled = False
         
         'Borrow
         txtBorrowNO.Enabled = False
         
         txtDetail.Enabled = False
         txtPayee2_1.Enabled = False
         txtPayee2_2.Enabled = False
         
         'Wage
         cboMonthOpt3.Enabled = False
         txtYearOpt3.Locked = True
         
         'Other
         txtDetail4.Enabled = False
         txtPayee4.Enabled = False
         txtAmout4.Enabled = False
         
         'Estimate
         cmdSupplier.Enabled = False
         txtVatRate4.Enabled = False
         txtSumVat.Enabled = False
         
      Case Ready:
         Call SetEnabledDocType(False)
         
         'Header
         txtPV.Enabled = False
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         
         'F128 Zone
'         cmdFindF128.Enabled = False
         txtPV.Enabled = False
         txtRemarkF128.Enabled = False
         grdData.Enabled = True
         
         'Borrow
         txtBorrowNO.Enabled = False
         
         txtDetail.Enabled = False
         txtPayee2_1.Enabled = False
         txtPayee2_2.Enabled = False
         
         'Wage
         cboMonthOpt3.Enabled = False
         txtYearOpt3.Locked = True
         
         'Other
         txtDetail4.Enabled = False
         txtPayee4.Enabled = False
         txtAmout4.Enabled = False
         
         'estimate
         txtUseAmt.Enabled = False
         txtVatAmt.Enabled = False
         txtVatRate.Enabled = False
         txtVatRate4.Enabled = False
         txtSumVat.Enabled = False
         cmdEditEstimateD.Enabled = False
         cmdSupplier.Enabled = False
         
      Case Add
      
         If gUser.ORG_CENTER = "N" Then
            mskOrg.Enabled = False
            cmdFind.Enabled = False
         ElseIf gUser.ORG_CENTER = "Y" Then
            mskOrg.Enabled = True
            cmdFind.Enabled = True
         End If
      
         Call SetEnabledDocType(True)
         
         'Header
         txtPV.Enabled = True
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         
         'F128 Zone
'         cmdFindF128.Enabled = True
         txtRemarkF128.Enabled = True
         grdData.Enabled = True
         
         'Borrow
         txtBorrowNO.Enabled = True
         
         txtDetail.Enabled = True
         txtPayee2_1.Enabled = True
         txtPayee2_2.Enabled = True
         
         'Wage
         cboMonthOpt3.Enabled = True
         txtYearOpt3.Locked = False
         
         'Other
         txtDetail4.Enabled = True
         txtPayee4.Enabled = True
         txtAmout4.Enabled = True
         txtVatRate4.Enabled = True
         If Trim$(txtVatRate4.text) <> "" Then
            If val(Unformat_Money(txtVatRate4.text)) > 0 Then
               txtSumVat.Enabled = True
            Else
               txtSumVat.Enabled = False
            End If
         Else
            txtSumVat.Enabled = False
         End If
         
         SetFocusFirstTabIndex
         
      Case edit:
      
         mskOrg.Enabled = False
         cmdFind.Enabled = False

         Call SetEnabledDocType(False)
         
         'Header
         txtPV.Enabled = True
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         
         'F128 Zone
'         cmdFindF128.Enabled = True
         txtRemarkF128.Enabled = True
         grdData.Enabled = True
         
         'Borrow
         txtBorrowNO.Enabled = True
         
         txtDetail.Enabled = True
         txtPayee2_1.Enabled = True
         
         'Wage
         cboMonthOpt3.Enabled = True
         txtYearOpt3.Locked = False
         
         If mPVEstimateFlag = "Y" Then
            txtPV.Enabled = True And mPVEstimateStatus = "N"
            mskDate.Enabled = True And mPVEstimateStatus = "N"
            cmdCalen.Enabled = True And mPVEstimateStatus = "N"
            
            txtDetail4.Enabled = True And mPVEstimateStatus = "N"
            txtAmout4.Enabled = True And mPVEstimateStatus = "N"
            txtPayee4.Enabled = True And mPVEstimateStatus = "N"
            cmdSupplier.Enabled = True And mPVEstimateStatus = "N"
            'estimate
            fraPVEstimate.Enabled = True
            txtUseAmt.Enabled = True
            txtVatAmt.Enabled = True
            txtVatRate.Enabled = True
            txtVatRate4.Enabled = True
            If Trim$(txtVatRate4.text) <> "" Then
               If val(Unformat_Money(txtVatRate4.text)) > 0 Then
                  txtSumVat.Enabled = True
               Else
                  txtSumVat.Enabled = False
               End If
            Else
               txtSumVat.Enabled = False
            End If
            cmdEditEstimateD.Enabled = True
            grdPVEstD.Enabled = True
         Else
            cmdSupplier.Enabled = True And mDocStatus = "O"
            'Other
            txtDetail4.Enabled = True
            txtPayee4.Enabled = True
            txtAmout4.Enabled = True
            txtVatRate4.Enabled = True
            If Trim$(txtVatRate4.text) <> "" Then
               If val(Unformat_Money(txtVatRate4.text)) > 0 Then
                  txtSumVat.Enabled = True
               Else
                  txtSumVat.Enabled = False
               End If
            Else
               txtSumVat.Enabled = False
            End If
         End If

         SetFocusFirstTabIndex
         
         If CDbl(UnFormat_Number(txtAmount2.text)) > 0 Then
             txtPayee2_2.Enabled = True
         Else
             txtPayee2_2.Enabled = False
         End If

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         cmdFindF128.Enabled = False
      
         If iMode = Initial Or iMode = Ready Then
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = False
            
            cmdSaveDetail.Visible = False
            cmdCancelDetail.Visible = False
         ElseIf iMode = Add Or iMode = edit Then
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = True
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = False
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = False
            
            cmdSaveDetail.Visible = False
            cmdCancelDetail.Visible = False
         End If
      Case Ready
         cmdFindF128.Enabled = True
      
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = True
         cmdEditDetail.Visible = True: cmdEditDetail.Enabled = True
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = True
            
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
      Case Add
         cmdFindF128.Enabled = True
      
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
            
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional ByVal DefaultUserOrg As Boolean = False, Optional ByVal ClearDocNo_Date As Boolean = True)
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
         If ClearDocNo_Date Then
            obj.text = ""
         ElseIf obj.name <> "txtPV" Then
            obj.text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox And obj.name <> "mskOrg" Then
         If ClearDocNo_Date Then
            obj.text = ClearMskEd(obj)
         ElseIf obj.name <> "mskDate" Then
            obj.text = ""
         End If
      End If
   Next
   
   cboMonthOpt3.listindex = -1
   chkPVEstimateFlag.value = UNCHECKED
   If (Not mCArray Is Nothing Or mCArray.ItemCount > 0) Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If (Not mCArrayDel Is Nothing Or mCArrayDel.ItemCount > 0) Then
     mCArrayDel.Clear
   End If
   
   If DefaultUserOrg Then
      Call SetDefaultUserOrg(mskOrg, txtOrgName, mClsOrg)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub DisableField(txtData As Boolean, mskData As Boolean, opData As Boolean)
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtDateDetail" And obj.name <> "txtOrgName" And obj.name <> "txtF128_PAYEE" And obj.name <> "txtF128" And obj.name <> "txtTotal" And obj.name <> "txtTotalAmount" And obj.name <> "txtAmountDetail" And obj.name <> "txtCreateDate" And obj.name <> "txtCreateUser" And obj.name <> "txtUpdateDate" And obj.name <> "txtUpdateUser" And obj.name <> "txtYearOpt3" Then
         obj.Locked = txtData
      ElseIf TypeOf obj Is MaskEdBox And obj.name <> "mskOrg" Then
         obj.Enabled = mskData
      ElseIf TypeOf obj Is OptionButton Then
         obj.Enabled = opData
      End If
   Next
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableField")
   Err.Raise gErrhandler.LastErrNo, "DisableField", gErrhandler.LastErrMsg
End Sub

Private Sub SumTotalAmount()
On Error GoTo ErrHandle
Dim i As Long

   txtTotal.text = ""
   
   For i = 1 To grdData.Rowcount
      txtTotal.text = Format_Number(val(UnFormat_Number(txtTotal.text)) + val(UnFormat_Number(mCArray(i, COL.C_TOTAL_AMT))))
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumTotalAmount")
   Err.Raise gErrhandler.LastErrNo, "SumTotalAmount", gErrhandler.LastErrMsg
End Sub

Private Function ValidateDetail(Optional ValidateType As enum_ValidateType) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim month As String
Dim year As String
Dim yearDif As String
Dim tmpDate As String

Dim grdDataRow As Integer
   grdDataRow = grdData.row

   ValidateDetail = False
   If txtF128.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblF128.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF128.Visible = True And txtF128.Enabled = True Then
         txtF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If mF128_ID = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblF128.Caption & " ให้ถูกต้อง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF128.Visible = True And txtF128.Enabled = True Then
         txtF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Select Case ValidateType
      Case VALIDATE_INSERT

         If Not ChkDupGridData(mCArray, mF128DebitID, grdData.ItemCount + 1, COL.C_DEBIT_ID) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblF128.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cmdFindF128.Visible And cmdFindF128.Enabled Then
               cmdFindF128.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If grdData.ItemCount > 0 Then
            If mCArray(1, COL.C_PAYEE) <> txtF128_PAYEE.text Then
               Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องเป็นผู้ขายเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cmdFindF128.Visible And cmdFindF128.Enabled Then
                  cmdFindF128.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If

            If mCArray(1, COL.C_MAP_ACC_CODE) <> txtMapAccCode.text Then
               Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องมีการตั้งเจ้าหนี้ใบสำคัญจ่ายที่รหัสบัญชีเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cmdFindF128.Visible And cmdFindF128.Enabled Then
                  cmdFindF128.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If

            tmpDate = mCArray(1, COL.C_DOC_DATE)
            If InStr(tmpDate, "-") <> 0 Then
               tmpDate = ThaiDate(tmpDate)
            End If

            month = Mid$(tmpDate, InStr(tmpDate, "/") + 1, InStr(InStr(tmpDate, "/"), tmpDate, "/") - 1)
            year = Right(tmpDate, 4)
            If val(month) > 9 Then
               year = val(year) + 1
            End If

            tmpDate = mF128DocDate
            If InStr(tmpDate, "-") <> 0 Then
               tmpDate = ThaiDate(tmpDate)
            End If

            month = Mid$(tmpDate, InStr(tmpDate, "/") + 1, InStr(InStr(tmpDate, "/"), tmpDate, "/") - 1)
            yearDif = Right(tmpDate, 4)
            If val(month) > 9 Then
               yearDif = val(yearDif) + 1
            End If

            If val(year) <> val(yearDif) Then
               Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องเป็น\nปีงบประมาณเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cmdFindF128.Visible And cmdFindF128.Enabled Then
                  cmdFindF128.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

      Case VALIDATE_UPDATE
         If Not ChkDupGridData(mCArray, txtF128.text, grdData.row, COL.C_DOC_NO) Then
           Call GetResMsg(0, GetMsg(Duplicate_Data, lblF128.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cmdFindF128.Visible And cmdFindF128.Enabled Then
               cmdFindF128.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If grdData.ItemCount > 1 Then
            If mCArray(1, COL.C_PAYEE) <> txtF128_PAYEE.text Then
               Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องเป็นผู้ขายเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cmdFindF128.Visible And cmdFindF128.Enabled Then
                  cmdFindF128.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If

            If mCArray(1, COL.C_MAP_ACC_CODE) <> txtMapAccCode.text Then
               Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องมีการตั้งเจ้าหนี้ใบสำคัญจ่ายที่รหัสบัญชีเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cmdFindF128.Visible And cmdFindF128.Enabled Then
                  cmdFindF128.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If

            tmpDate = mCArray(grdDataRow, COL.C_DOC_DATE)
            If InStr(tmpDate, "-") <> 0 Then
               tmpDate = ThaiDate(tmpDate)
            End If

            month = Mid$(tmpDate, InStr(tmpDate, "/") + 1, InStr(InStr(tmpDate, "/"), tmpDate, "/") - 1)
            year = Right(tmpDate, 4)
            If val(month) > 9 Then
               year = val(year) + 1
            End If

            tmpDate = mF128DocDate
            If InStr(tmpDate, "-") <> 0 Then
               tmpDate = ThaiDate(tmpDate)
            End If

            month = Mid$(tmpDate, InStr(tmpDate, "/") + 1, InStr(InStr(tmpDate, "/"), tmpDate, "/") - 1)
            yearDif = Right(tmpDate, 4)
            If val(month) > 9 Then
               yearDif = val(yearDif) + 1
            End If

            If val(year) <> val(yearDif) Then
               Call GetResMsg(0, "รวม พ.1-28 เป็นใบสำคัญจ่าย ต้องเป็น\nปีงบประมาณเดียวกัน", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cmdFindF128.Visible And cmdFindF128.Enabled Then
                  cmdFindF128.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End Select

   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
ValidateData = False

   mskOrg.tag = ""
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, "หน่วยงาน", True, mClsOrg) Then
      mLock.UnlockUI
      If mskOrg.Visible = True And mskOrg.Enabled = True Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPV.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPV.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPV.Visible = True And txtPV.Enabled = True Then
         txtPV.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate.text, True, , lblDate.Caption, , True) Then
      mLock.UnlockUI
      If mskDate.Visible = True And mskDate.Enabled = True Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If op1.value Then

      If Trim$(txtRemarkF128.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtRemarkF128.Visible = True And txtRemarkF128.Enabled = True Then
            txtRemarkF128.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If grdData.Rowcount < 1 Then
         Call GetResMsg(0, GetMsg(Require_Data_InGrid, " รายการ พ.1-28 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
   ElseIf op2.value Then

      If Trim$(txtBorrowNO.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtBorrowNO.Visible = True And txtBorrowNO.Enabled = True Then
            txtBorrowNO.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If iMode = Add Then
            If mBorrowID = "" Then
               If Trim$(txtBorrowNO.text) <> "" Then
                  If Not ListBorrow Then
                     mLock.UnlockUI
                     If txtBorrowNO.Visible = True And txtBorrowNO.Enabled = True Then
                        txtBorrowNO.SetFocus
                     End If
                     GoTo BEFORE_EXIT
                  End If
               End If

               If Not GetBorrowDetail Then
                  mLock.UnlockUI
                  If txtBorrowNO.Visible = True And txtBorrowNO.Enabled = True Then
                     txtBorrowNO.SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
            End If
         End If

         If mBorrowID = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBorrowNO.Visible = True And txtBorrowNO.Enabled = True Then
               txtBorrowNO.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If

      If Trim$(txtDetail.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDetail.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDetail.Visible = True And txtDetail.Enabled = True Then
            txtDetail.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtPayee2_1.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPayTo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPayee2_1.Visible = True And txtPayee2_1.Enabled = True Then
            txtPayee2_1.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If val(UnFormat_Number(txtAmount1.text)) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblAmount1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAmount1.Visible = True And txtAmount1.Enabled = True Then
            txtAmount1.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

   ElseIf op3.value Or op4.value Then
      If op3.value = True Then optInPay.value = True
      If optOutPay.value = False And optInPay.value = False Then
            MsgBox GetMsg(Missing_Data, "ประเภทผู้รับเงิน"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If optOutPay.Visible And optOutPay.Enabled Then
               optOutPay.SetFocus
            End If
            GoTo BEFORE_EXIT
      End If

      If op3.value Then
         If cboMonthOpt3.listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "เดือนที่จ่ายค่าจ้าง"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboMonthOpt3.Visible And cboMonthOpt3.Enabled Then
               cboMonthOpt3.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If Trim$(txtYearOpt3.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีที่จ่ายค่าจ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtYearOpt3.Visible = True And txtYearOpt3.Enabled = True Then
               txtYearOpt3.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If Not AccValidate_Lengh(txtYearOpt3.text, "ปีที่จ่ายค่าจ้าง", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearOpt3.Visible And txtYearOpt3.Enabled Then
               txtYearOpt3.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If

      If Trim$(txtDetail4.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDetailSalary.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDetail4.Visible = True And txtDetail4.Enabled = True Then
            txtDetail4.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If Trim$(txtPayee4.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPayTo_Salary.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPayee4.Visible = True And txtPayee4.Enabled = True Then
            txtPayee4.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If val(UnFormat_Number(txtAmout4.text)) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblAmount_Salary.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAmout4.Visible = True And txtAmout4.Enabled = True Then
            txtAmout4.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub txtAmount1_Change()
On Error GoTo ErrHandle

   txtTotalAmount.text = Format_Number(CDbl(UnFormat_Number(txtAmount1.text)) _
                                     + CDbl(UnFormat_Number(txtAmount2.text)))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmount2_Change()
On Error GoTo ErrHandle

   txtTotalAmount.text = Format_Number(CDbl(UnFormat_Number(txtAmount1.text)) _
                                    + CDbl(UnFormat_Number(txtAmount2.text)))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearOther()
On Error GoTo ErrHandle

   txtDetail4.text = ""
   txtPayee4.text = ""
   txtAmout4.text = ""
   txtSupplierCode.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearOther")
   Err.Raise gErrhandler.LastErrNo, "ClearOther", gErrhandler.LastErrMsg
End Sub

Private Sub ClearBorrow(ExceptDocNo As Boolean)
On Error GoTo ErrHandle

   If Not ExceptDocNo Then
      txtBorrowNO.text = ""
   End If
   
   mBorrowID = ""
   
'   txtDetail.text = ""
   txtPayee2_1.text = ""
   txtAmount1.text = ""
   txtPayee2_2.text = ""
   txtAmount2.text = ""
   
   txtTotalAmount.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearBorrow")
   Err.Raise gErrhandler.LastErrNo, "ClearBorrow", gErrhandler.LastErrMsg
End Sub

Private Sub txtAmout4_Change()
On Error GoTo ErrHandle

      If mLockUIForEvent Then GoTo BEFORE_EXIT
      Call MoneyAndVatChange4
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmout4_Change")
   Err.Raise gErrhandler.LastErrNo, "txtAmout4_Change", gErrhandler.LastErrMsg
End Sub


Private Sub txtSumVat_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If mLockUIForEvent Then GoTo BEFORE_EXIT
   Call VatAmtChange4

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSumVat_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVatRate4_Change()
On Error GoTo ErrHandle

      If mLockUIForEvent Then GoTo BEFORE_EXIT
      Call MoneyAndVatChange4
         
      If Trim$(txtVatRate4.text) <> "" Then
         If val(Unformat_Money(txtVatRate4.text)) > 0 Then
            txtSumVat.Enabled = True
         Else
            txtSumVat.Enabled = False
         End If
      Else
         txtSumVat.Enabled = False
      End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVatRate4_Change")
   Err.Raise gErrhandler.LastErrNo, "txtVatRate4_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtBorrowNO_Change()
On Error GoTo ErrHandle

   Call ClearBorrow(True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowNO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowNO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim SearchOrgOption As Long

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If txtBorrowNO.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBorrowNO.Visible = True And txtBorrowNO.Enabled = True Then
         txtBorrowNO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call ClearBorrow(True)
   
   If gUser.ORG_CENTER = "Y" Then SearchOrgOption = ONLY_CENTER_ORG _
                             Else SearchOrgOption = ONLY_NOT_CENTER_ORG
   If Not GetOrg_Acc(mClsOrg, mskOrg, SearchOrgOption) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.text = mClsOrg.Org_Name
   
   If Not ListBorrow Then
      mLock.UnlockUI
      Call ClearBorrow(True)
      If txtBorrowNO.Visible And txtBorrowNO.Enabled Then
         txtBorrowNO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetBorrowDetail Then
      mLock.UnlockUI
      If txtBorrowNO.Visible And txtBorrowNO.Enabled Then
         txtBorrowNO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowNO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectOp1(Optional ByVal ClearDocNo_Date As Boolean = True)
On Error GoTo ErrHandle

   fraF128.Visible = True
   fraBorrow.Visible = False
   fraOther.Visible = False
   fraF128.Enabled = True
   fraBorrow.Enabled = False
   fraOther.Enabled = False
   fraPVEstimate.Visible = False
   fraPVEstimate.Enabled = False
   chkPVEstimateFlag.Visible = False
   
   fraOpt3.Visible = False
   
   Call ClearField(, ClearDocNo_Date)
   If op1.value = True Then
        optOutPay.value = True
        optInPay.value = False
        fraPayeeType.Visible = False
   End If
   
   SetFocusFirstTabIndex
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOp1")
   Err.Raise gErrhandler.LastErrNo, "SelectOp1", gErrhandler.LastErrMsg
End Sub

Private Sub MoneyAndVatChange()
On Error GoTo ErrHandle

      txtNoVatAmt.text = Format_Number(str$(val(Unformat_Money(txtUseAmt.text)) * 100 / (100 + val(txtVatRate.text))))
      txtVatAmt.text = Format_Number(Unformat_Money(txtUseAmt.text) - Unformat_Money(txtNoVatAmt.text))
      txtIncludeVatAmt.text = Format_Number(val(Unformat_Money(txtNoVatAmt.text)) + val(Unformat_Money(txtVatAmt.text)))
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoneyAndVatChange")
   Err.Raise gErrhandler.LastErrNo, "MoneyAndVatChange", gErrhandler.LastErrMsg
End Sub

Private Sub MoneyAndVatChange4()
On Error GoTo ErrHandle

      If Not (Trim(txtVatRate4.text) = "") Then
        If Not (Trim(txtAmout4.text) = "") Then
            txtNoVat.text = Format_Number(str$(val(Unformat_Money(txtAmout4.text)) * 100 / (100 + val(txtVatRate4.text))))
            txtSumVat.text = Format_Number(Unformat_Money(txtAmout4.text) - Unformat_Money(txtNoVat.text))
        Else
            txtNoVat.text = ""
            txtSumVat.text = ""
        End If
      Else
        If Not (Trim(txtAmout4.text) = "") Then
            txtNoVat.text = txtAmout4.text
        Else
            txtNoVat.text = ""
        End If
        txtSumVat.text = ""
      End If
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoneyAndVatChange4")
   Err.Raise gErrhandler.LastErrNo, "MoneyAndVatChange4", gErrhandler.LastErrMsg
End Sub

Private Sub VatAmtChange4()
On Error GoTo ErrHandle

   If Not (Trim(txtVatRate4.text) = "") Then
      If Not (Trim(txtAmout4.text) = "") Then
         If Not (Trim(txtSumVat.text) = "") Then
            If val(Unformat_Money(txtVatRate4.text)) > 0 Then
               txtNoVat.text = Format_Number(CStr(val(Unformat_Money(txtAmout4.text)) - val(Unformat_Money(txtSumVat.text))))
            Else
               txtNoVat.text = txtAmout4.text
               txtSumVat.text = "0"
            End If
         Else
            txtNoVat.text = txtAmout4.text
         End If
      Else
         txtNoVat.text = ""
         txtSumVat.text = ""
      End If
   Else
      If Not (Trim(txtAmout4.text) = "") Then
         txtNoVat.text = txtAmout4.text
      Else
         txtNoVat.text = ""
      End If
      txtSumVat.text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VatAmtChange4")
   Err.Raise gErrhandler.LastErrNo, "VatAmtChange4", gErrhandler.LastErrMsg
End Sub

Private Sub txtPayee4_Change()
On Error GoTo ErrHandle
    
    If mLockUIForEvent Then GoTo BEFORE_EXIT
    s_SUPPLIER_ID = ""
    mSupplierCode = ""
    txtSupplierCode.text = ""
        
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayee4_Change")
   Err.Raise gErrhandler.LastErrNo, "txtPayee4_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtUseAmt_Change()
On Error GoTo ErrHandle

      Call MoneyAndVatChange
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtUseAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVatAmt_Change()
On Error GoTo ErrHandle

   txtNoVatAmt.text = Format_Number(Unformat_Money(txtUseAmt.text) - Unformat_Money(txtVatAmt.text))
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVatAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtVatRate_Change()
On Error GoTo ErrHandle

   Call MoneyAndVatChange
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVatRate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub keepRecDel()
On Error GoTo ErrHandle
ReDim pData(COL.C_COUNT) As String
   
   ReDim pData(COL.C_COUNT) As String
   
   pData(COL.C_PAYEE) = mF128Payee
   pData(COL.C_E6_F128_ID) = ""
   pData(COL.C_E10_F128_ID) = ""
   pData(COL.C_E11_F128_1_ID) = ""
   pData(COL.C_E11_F128_1_ID) = ""
   pData(COL.C_F128_ID) = ""
   
   Select Case mF128DocReqType
      Case gDOC_REQ_TYPE_A1
         pData(COL.C_F128_ID) = mF128_ID
      Case gDOC_REQ_TYPE_E6
         pData(COL.C_E6_F128_ID) = mF128_ID
      Case gDOC_REQ_TYPE_E10
         pData(COL.C_E10_F128_ID) = mF128_ID
      Case gDOC_REQ_TYPE_E11
         pData(COL.C_E11_F128_1_ID) = mF128_ID
   End Select
   
   pData(COL.C_DOC_NO) = mF128DocNo
   pData(COL.C_DOC_DATE) = mF128DocDate
   pData(COL.C_PAYEE) = mF128Payee
   pData(COL.C_MAP_ACC_CODE) = mF128MapAccCode
   pData(COL.C_TOTAL_AMT) = mF128TotalAmount
   pData(COL.C_REQ_TYPE) = mF128DocReqType
   pData(COL.C_BUDGET_YEAR) = mF128BudgetYear
   
   pData(COL.C_DEBIT_ID) = mF128DebitID
   mCArrayDel.Add pData
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "keepRecDel")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
