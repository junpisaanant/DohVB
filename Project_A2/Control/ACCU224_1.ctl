VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ACCU224_1 
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   7455
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12855
   LockControls    =   -1  'True
   ScaleHeight     =   7455
   ScaleWidth      =   12855
   Begin VB.Frame fraDocDate 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      Height          =   465
      Left            =   5310
      TabIndex        =   85
      Top             =   150
      Width           =   5985
      Begin EMS.SmartTextBox txtRefDocDate 
         Height          =   315
         Left            =   900
         TabIndex        =   87
         TabStop         =   0   'False
         Top             =   30
         Width           =   1200
         _ExtentX        =   2117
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
      Begin EMS.SmartTextBox txtRefRenterName 
         Height          =   315
         Left            =   2580
         TabIndex        =   88
         TabStop         =   0   'False
         Top             =   30
         Width           =   3270
         _ExtentX        =   5768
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
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้เช่า"
         Height          =   195
         Left            =   2160
         TabIndex        =   89
         Top             =   90
         Width           =   360
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่หนังสือ"
         Height          =   195
         Left            =   30
         TabIndex        =   86
         Top             =   90
         Width           =   795
      End
   End
   Begin VB.Frame fraRenter 
      BackColor       =   &H00E8EFE0&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      Height          =   345
      Left            =   5310
      TabIndex        =   79
      Top             =   180
      Width           =   5895
      Begin VB.ComboBox cboRenterType 
         Height          =   315
         Left            =   375
         Style           =   2  'Dropdown List
         TabIndex        =   81
         Top             =   0
         Width           =   1950
      End
      Begin VB.CommandButton cmdRenter 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   330
         Left            =   3045
         TabIndex        =   80
         Top             =   0
         Width           =   375
      End
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   3465
         TabIndex        =   82
         TabStop         =   0   'False
         Top             =   0
         Width           =   2430
         _ExtentX        =   4286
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
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   2325
         TabIndex        =   83
         Top             =   0
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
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
      Begin VB.Label lblUser 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   0
         TabIndex        =   84
         Top             =   60
         Width           =   360
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00E8EFE0&
      Height          =   4525
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11460
      Begin VB.ComboBox cboRentMonth 
         Enabled         =   0   'False
         Height          =   315
         Left            =   6585
         Style           =   2  'Dropdown List
         TabIndex        =   91
         Top             =   4095
         Width           =   1485
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการชำระค่าเช่า"
         Height          =   3375
         Left            =   90
         TabIndex        =   24
         Top             =   630
         Width           =   7740
         Begin EMS.SmartTextBox txtTot 
            Height          =   315
            Left            =   6380
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   2880
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   192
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
         Begin EMS.SmartTextBox txtVat 
            Height          =   315
            Left            =   6380
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   2520
            Width           =   1200
            _ExtentX        =   2117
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtNet 
            Height          =   315
            Left            =   6380
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtS 
            Height          =   315
            Left            =   6380
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   1800
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtO 
            Height          =   315
            Left            =   6380
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1440
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtc 
            Height          =   315
            Left            =   6380
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1080
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtV 
            Height          =   315
            Left            =   6380
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   720
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtTotPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   2880
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtVatPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   2520
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtNetPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtSPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   35
            Top             =   1800
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtOPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   36
            Top             =   1440
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtCPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   37
            Top             =   1080
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtVPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   38
            Top             =   720
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtRemainTotAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   2880
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRemainVatAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   2520
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRemainNetAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRemainSAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   1800
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRemainOAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   1440
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRemainCAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   1080
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRemainVAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   720
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtInvTotAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   2880
            Width           =   1200
            _ExtentX        =   2117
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
            ForeColor       =   12582912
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
         Begin EMS.SmartTextBox txtInvVatAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   2520
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtInvNewAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   2160
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtInvSAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   1800
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtInvOAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   1440
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtInvCAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   1080
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtInvVAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   720
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtW 
            Height          =   315
            Left            =   6380
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   360
            Width           =   1200
            _ExtentX        =   2117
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
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtWPayAmt 
            Height          =   315
            Left            =   5130
            TabIndex        =   54
            Top             =   360
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtRemainWAmt 
            Height          =   315
            Left            =   3890
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   360
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtInvWAmt 
            Height          =   315
            Left            =   2635
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   360
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtSSeqNo 
            Height          =   315
            Left            =   1980
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   1800
            Width           =   600
            _ExtentX        =   1058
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
         Begin EMS.SmartTextBox txtOSeqNo 
            Height          =   315
            Left            =   1980
            TabIndex        =   58
            TabStop         =   0   'False
            Top             =   1440
            Width           =   600
            _ExtentX        =   1058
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
         Begin EMS.SmartTextBox txtCSeqNo 
            Height          =   315
            Left            =   1980
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   1080
            Width           =   600
            _ExtentX        =   1058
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
         Begin EMS.SmartTextBox txtVSeqNo 
            Height          =   315
            Left            =   1980
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   720
            Width           =   600
            _ExtentX        =   1058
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
         Begin EMS.SmartTextBox txtWSeqNo 
            Height          =   315
            Left            =   1980
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   360
            Width           =   600
            _ExtentX        =   1058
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
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "คงเหลือ"
            Height          =   195
            Left            =   6640
            TabIndex        =   74
            Top             =   135
            Width           =   540
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   5130
            TabIndex        =   73
            Top             =   135
            Width           =   1215
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ค้างชำระ"
            Height          =   195
            Left            =   4180
            TabIndex        =   72
            Top             =   135
            Width           =   600
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าตามใบแจ้งหนี้"
            Height          =   195
            Left            =   2520
            TabIndex        =   71
            Top             =   135
            Width           =   1425
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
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
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1790
            TabIndex        =   70
            Top             =   2925
            Width           =   780
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ภาษีมูลค่าเพิ่ม"
            Height          =   195
            Left            =   1595
            TabIndex        =   69
            Top             =   2565
            Width           =   975
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมจำนวนเงินไม่รวม VAT"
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
            Left            =   480
            TabIndex        =   68
            Top             =   2205
            Width           =   2100
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "รองานทุกกรณี (S)"
            Height          =   195
            Left            =   635
            TabIndex        =   67
            Top             =   1845
            Width           =   1230
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "งานนอกกรมฯ (O)"
            Height          =   195
            Left            =   635
            TabIndex        =   66
            Top             =   1485
            Width           =   1230
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "งานฉุกเฉิน/สาธารณะ (C)"
            Height          =   195
            Left            =   110
            TabIndex        =   65
            Top             =   1125
            Width           =   1755
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "งานอื่นๆ ของกรมฯ (V)"
            Height          =   195
            Left            =   335
            TabIndex        =   64
            Top             =   765
            Width           =   1530
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "งวดที่"
            Height          =   195
            Left            =   2080
            TabIndex        =   63
            Top             =   135
            Width           =   375
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "งานตามหน้าที่ปกติ (W) "
            Height          =   195
            Left            =   275
            TabIndex        =   62
            Top             =   405
            Width           =   1590
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชำระด้วย"
         Height          =   3375
         Left            =   7880
         TabIndex        =   3
         Top             =   630
         Width           =   3495
         Begin VB.ComboBox cboBookbankBO 
            Height          =   315
            Left            =   1200
            Style           =   2  'Dropdown List
            TabIndex        =   98
            Top             =   1530
            Width           =   2310
         End
         Begin VB.OptionButton optTransfer 
            BackColor       =   &H00E8EFE0&
            Caption         =   "โอนเงิน"
            Height          =   255
            Left            =   2100
            TabIndex        =   97
            Top             =   600
            Value           =   -1  'True
            Width           =   945
         End
         Begin VB.OptionButton optCheqe 
            BackColor       =   &H00E8EFE0&
            Caption         =   " เช็ค"
            Height          =   255
            Left            =   1170
            TabIndex        =   9
            Top             =   600
            Width           =   825
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00E8EFE0&
            Caption         =   "เงินสด"
            Height          =   255
            Left            =   240
            TabIndex        =   8
            Top             =   600
            Width           =   855
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Left            =   2220
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   2580
            Width           =   375
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   1080
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   1260
            Width           =   2310
         End
         Begin VB.ComboBox cboRvChequeType 
            Height          =   315
            Left            =   1080
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   930
            Width           =   2310
         End
         Begin VB.ComboBox cboBookbankTF 
            Height          =   315
            Left            =   1080
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   1590
            Width           =   2310
         End
         Begin EMS.SmartTextBox txtTotCash 
            Height          =   315
            Left            =   1440
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   240
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtRvChequeBrance 
            Height          =   315
            Left            =   1080
            TabIndex        =   11
            Top             =   1920
            Width           =   2310
            _ExtentX        =   4075
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   7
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
            Left            =   1080
            TabIndex        =   12
            Top             =   2250
            Width           =   2310
            _ExtentX        =   4075
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   12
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
            Left            =   1080
            TabIndex        =   13
            Top             =   2580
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
            Left            =   1650
            TabIndex        =   14
            Top             =   2910
            Width           =   1395
            _ExtentX        =   2461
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
         Begin VB.Label Label18 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่ชำระ"
            Height          =   195
            Left            =   90
            TabIndex        =   96
            Top             =   300
            Width           =   1185
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   0
            Left            =   3060
            TabIndex        =   23
            Top             =   300
            Width           =   285
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เช็คธนาคาร"
            Height          =   195
            Left            =   105
            TabIndex        =   22
            Top             =   1320
            Width           =   825
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   195
            Index           =   1
            Left            =   3105
            TabIndex        =   21
            Top             =   2970
            Width           =   285
         End
         Begin VB.Label lblDuesAmt 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าธรรมเนียมธนาคาร"
            Height          =   195
            Left            =   75
            TabIndex        =   20
            Top             =   2970
            Width           =   1515
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   450
            TabIndex        =   19
            Top             =   2640
            Width           =   480
         End
         Begin VB.Label lblRvChequeNo 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            Height          =   195
            Left            =   240
            TabIndex        =   18
            Top             =   2310
            Width           =   645
         End
         Begin VB.Label lblRvChequeBrance 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "สาขา"
            Height          =   195
            Left            =   600
            TabIndex        =   17
            Top             =   1980
            Width           =   330
         End
         Begin VB.Label lblRvChequeType 
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเช็ค"
            Height          =   195
            Left            =   75
            TabIndex        =   16
            Top             =   990
            Width           =   855
         End
         Begin VB.Label lblBookBank 
            AutoSize        =   -1  'True
            BackColor       =   &H80000018&
            BackStyle       =   0  'Transparent
            Caption         =   "โอนเข้าบัญชี"
            Height          =   195
            Left            =   60
            TabIndex        =   15
            Top             =   1650
            Width           =   870
         End
      End
      Begin VB.CommandButton cmdRefDocNo 
         Caption         =   "..."
         Height          =   320
         Left            =   4890
         TabIndex        =   2
         Top             =   180
         Width           =   375
      End
      Begin VB.CheckBox chkInv 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อ้างอิงใบแจ้งหนี้"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   180
         Value           =   1  'Checked
         Width           =   1485
      End
      Begin EMS.SmartTextBox txtDepenserName 
         Height          =   315
         Left            =   1140
         TabIndex        =   75
         Top             =   4095
         Width           =   4395
         _ExtentX        =   7752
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
      Begin EMS.SmartTextBox txtRefDocNo 
         Height          =   315
         Left            =   3180
         TabIndex        =   76
         Top             =   180
         Width           =   1665
         _ExtentX        =   2937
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
      Begin EMS.SmartTextBox txtRentYear 
         Height          =   315
         Left            =   8760
         TabIndex        =   93
         Top             =   4095
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   2575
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
      Begin EMS.SmartTextBox txtInvBudgetYear 
         Height          =   315
         Left            =   10640
         TabIndex        =   94
         TabStop         =   0   'False
         Top             =   4080
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   2575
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
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าของปีงบฯ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9480
         TabIndex        =   95
         Top             =   4140
         Width           =   1095
      End
      Begin VB.Label lblRentYear 
         BackStyle       =   0  'Transparent
         Caption         =   "ปี พ.ศ."
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8175
         TabIndex        =   92
         Top             =   4155
         Width           =   495
      End
      Begin VB.Label lblRentMonth 
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าเดือน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5660
         TabIndex        =   90
         Top             =   4155
         Width           =   840
      End
      Begin VB.Label lblReceipt 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BackStyle       =   0  'Transparent
         Caption         =   "ได้รับเงินจาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   100
         TabIndex        =   78
         Top             =   4155
         Width           =   930
      End
      Begin VB.Label lblDocRef 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงใบแจ้งหนี้เลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   1650
         TabIndex        =   77
         Top             =   240
         Width           =   1470
      End
   End
End
Attribute VB_Name = "ACCU224_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU224_1"
Private Const SCREEN_ID = "ACCU224_1"
Private Const TITLE_NAME = "ACCU224_1"
Private iMode  As Enum_ScrMode

Event InvlidPrecondition(ControlName As String)
Private mArrayBank As CgrdArray
Private mArrayBookBankTF As CgrdArray
Private mArrayBookBankBO As CgrdArray
Private mClsJourna As clsAccJournal
Private mClsRenter As clsRenter
Private mDepenserName As String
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
Private mDocBudgetYear As String
Private mVatPercent As String
Private mCheckInv As String
Private jrBudgetYear As String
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

Public Property Let checkInv(val As String)
   mCheckInv = val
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

'Private Function IsFilling() As Boolean
'   IsFilling = (m_nLockFilling > 0)
'End Function
'
'Private Sub LockFilling()
'   m_nLockFilling = m_nLockFilling + 1
'End Sub
'
'Private Sub UnLockFilling()
'   m_nLockFilling = m_nLockFilling - 1
'End Sub

Private Sub ClearRenterField()
On Error GoTo ErrHandle

   cboRenterType.listindex = -1
   txtRenterCode.Text = ""
   txtRenterCode.tag = ""
   txtRenterName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearRenterField")
   err.Raise gErrhandler.LastErrNo, "ClearRenterField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearRefDocField()
On Error GoTo ErrHandle
   txtRefDocNo.Text = ""
   txtRefDocNo.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearRefDocField")
   err.Raise gErrhandler.LastErrNo, "ClearRefDocField", gErrhandler.LastErrMsg
End Sub

Private Sub OnChkInvChange(bVal As Boolean)
On Error GoTo ErrHandle

   If Not bVal Then
      txtRefDocNo.Locked = True
      cmdRefDocNo.Enabled = False
      cboRenterType.Enabled = False
      txtRenterCode.Locked = True
      cmdRenter.Enabled = False
      fraDocDate.Visible = False
      cboRentMonth.Enabled = False
      txtRentYear.Enabled = False

   ElseIf val(chkInv.value) <> 0 Then
      txtRefDocNo.Locked = Not bVal
      cmdRefDocNo.Enabled = bVal
      cboRenterType.Enabled = False
      txtRenterCode.Locked = True
      cmdRenter.Enabled = False
      optCash.value = True
      Call ClearRefDocField
      txtVatPayAmt.Enabled = False
      cboRentMonth.Enabled = Not bVal
      txtRentYear.Enabled = Not bVal

   Else
      txtRefDocNo.Locked = True
      cmdRefDocNo.Enabled = False
      cboRenterType.Enabled = bVal
      txtRenterCode.Locked = Not bVal
      cmdRenter.Enabled = bVal
      optCash.value = True
      Call ClearRefDocField
      txtVatPayAmt.Enabled = mVatFlag
      If cboRenterType.ListCount > 0 Then cboRenterType.Text = RENTER_TYPE_DESC_A
      cboRentMonth.Enabled = True
      txtRentYear.Enabled = True
   End If

   If val(chkInv.value) <> 0 Then
      fraDocDate.Visible = True
      fraRenter.Visible = False
      lblDocRef.ForeColor = CONST_TEXT_RED
   Else
      fraDocDate.Visible = False
      fraRenter.Visible = True
      lblDocRef.ForeColor = CONST_TEXT_BLACK
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnChkInvChange")
   err.Raise gErrhandler.LastErrNo, "OnChkInvChange", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle

   txtWPayAmt.Locked = Not bVal
   txtVPayAmt.Locked = Not bVal
   txtCPayAmt.Locked = Not bVal
   txtOPayAmt.Locked = Not bVal
   txtSPayAmt.Locked = Not bVal
   txtVatPayAmt.Enabled = False
   txtDepenserName.Locked = Not bVal
   cboRentMonth.Enabled = Not bVal
   txtRentYear.Enabled = Not bVal
   chkInv.Enabled = bVal And cBoolTag(mCheckInv)
   optCash.Enabled = bVal
   optCheqe.Enabled = bVal
   optTransfer.Enabled = bVal And mHavePermissionBankTransf

   Call OnChkInvChange(bVal)

   cboBookbankBO.Enabled = bVal And optTransfer.value
   txtDuesAmt.Enabled = bVal And (optCheqe.value Or optTransfer.value)

   bVal = optCheqe.value And bVal

   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   cboBookbankTF.Enabled = bVal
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
         Call OnPayAmtChange
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Function

Public Function ClearField(Optional bClearHeader As Boolean = False, Optional bClearChkInv As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control

   For Each ctrl In UserControl.Controls
      If ctrl.name <> txtRefDocNo.name And ctrl.name <> chkInv.name Then
         Call ClearControlData(ctrl)
      Else
         If bClearHeader Then
            If ctrl.name = chkInv.name And bClearChkInv Then Call ClearControlData(ctrl)
         End If
      End If
   Next ctrl

   txtRefDocNo.tag = ""
   txtRenterCode.tag = ""
   txtRenterCode.Text = ""
   txtRenterName.Text = ""

   optCash.value = True

   If bClearHeader Then SetDefaultControl
   Call OnPayAmtChange
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub GetData()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub OnRvChequeTypeChange()
On Error GoTo ErrHandle
   If optCheqe.value Then
      cboBookbankTF.Enabled = (cboRvChequeType.listindex = 2) And iMode = Add And cboRvChequeType.Enabled And cboRvChequeType.Text <> ""
      txtDuesAmt.Enabled = (cboRvChequeType.listindex = 2) And iMode = Add And cboRvChequeType.Enabled And cboRvChequeType.Text <> ""
   End If

   If cboRvChequeType.listindex = 2 Then
      lblRvChequeNo.Caption = "เลขที่บัญชี"
      txtRvChequeNo.MaxLength = 20
      lblBank.ForeColor = &H80000012
      lblRvChequeBrance.ForeColor = &H80000012
      lblRvChequeNo.ForeColor = &H80000012
      lblDate.ForeColor = &H80000012
      cboBank.listindex = -1
      txtRvChequeBrance.Text = ""
      txtRvChequeNo.Text = ""
      mskDate.Text = ClearMskEd(mskDate)
      cmdDate.Enabled = False
      cboBank.Enabled = False
      txtRvChequeBrance.Enabled = False
      txtRvChequeNo.Enabled = False
      mskDate.Enabled = False

      If gUser.IsOrgCenter Then
            lblBookBank.ForeColor = &HFF0000
      Else
            lblBookBank.ForeColor = &H80000012
      End If

   ElseIf cboRvChequeType.Text <> "" And cboRvChequeType.listindex <> 2 Then
      lblRvChequeNo.Caption = "เลขที่เช็ค"
      txtRvChequeNo.MaxLength = 8
      lblBank.ForeColor = &HFF0000
      lblRvChequeBrance.ForeColor = &HFF0000
      lblRvChequeNo.ForeColor = &HFF0000
      lblDate.ForeColor = &HFF0000
      lblBookBank.ForeColor = &H80000012
      cboBank.Enabled = True
      txtRvChequeBrance.Enabled = True
      txtRvChequeNo.Enabled = True
      mskDate.Enabled = True
      cmdDate.Enabled = True
      cboBookbankTF.listindex = -1
      cboBookbankBO.listindex = -1
      txtDuesAmt.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnRvChequeTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnRvChequeTypeChange", gErrhandler.LastErrMsg
End Sub

Private Sub cboBookbankBO_Click()
On Error GoTo ErrHandle
   If optTransfer.value And cboBookbankBO.listindex <> -1 Then
      txtRvChequeNo.Text = Format_BookBankNo(mArrayBookBankBO(cboBookbankBO.listindex + 1, COL_BOOK_BANK.BOOK_BANK_NO))
   Else
      txtRvChequeNo.Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookbankBO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBookbankTF_Click()
On Error GoTo ErrHandle
   If optCheqe.value And cboBookbankTF.listindex <> -1 Then
      txtRvChequeNo.Text = Format_BookBankNo(mArrayBookBankTF(cboBookbankTF.listindex + 1, COL_BOOK_BANK.BOOK_BANK_NO))
   Else
      txtRvChequeNo.Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookbankTF_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBookbankTF_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If optCheqe.value And cboBookbankTF.listindex <> -1 Then
      txtRvChequeNo.Text = Format_BookBankNo(mArrayBookBankTF(cboBookbankTF.listindex + 1, COL_BOOK_BANK.BOOK_BANK_NO))
   Else
      txtRvChequeNo.Text = ""
   End If

   GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookbankTF_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBookbankTF_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If optCheqe.value And cboBookbankTF.listindex <> -1 Then
      txtRvChequeNo.Text = Format_BookBankNo(mArrayBookBankTF(cboBookbankTF.listindex + 1, COL_BOOK_BANK.BOOK_BANK_NO))
   Else
      txtRvChequeNo.Text = ""
   End If

   GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBookbankTF_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Change()
On Error GoTo ErrHandle

   If txtInvTotAmt.Text = "" Or txtInvTotAmt.Text = "-" Then GoTo BEFORE_EXIT
   Call ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle

   txtRenterCode.tag = ""
   txtRenterCode.Text = ""
   txtRenterName.Text = ""

BEFORE_EXIT:
   On Error Resume Next
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cboRvChequeType_Change()
On Error GoTo ErrHandle
   Call OnRvChequeTypeChange
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRvChequeType_Change")
   err.Raise gErrhandler.LastErrNo, "cboRvChequeType_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboRvChequeType_Click()
On Error GoTo ErrHandle

   Call OnRvChequeTypeChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRvChequeType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkInv_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call OnChkInvChange(True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkInv_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRefDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not AccValidate_Lengh(mBudgetYear, "ค่าเช่าปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   Dim intDocBudgetYear As Integer
   Dim frm As frmACCS224_1s
   Set frm = New frmACCS224_1s
   frm.pBudgetYear = mBudgetYear
   frm.pRevenueTypeId = mRevenueTypeId
   Load frm

   frm.Show vbModal

   If frm.pCancel Then GoTo BEFORE_EXIT
   If mBudgetYear < frm.pBudgetYear Then
       MsgBox "ไม่สามารถเลือกเอกสารล่วงหน้าได้", vbExclamation, MSG_TITLE_EXCLAMATION
       Call ClearField
       mLock.UnlockUI
       txtRefDocNo.SetFocus
       GoTo BEFORE_EXIT
   End If

   mDocBudgetYear = frm.pBudgetYear
   txtRefDocNo.Text = frm.pInvDocNo
   intDocBudgetYear = CInt(mDocBudgetYear)
   If intDocBudgetYear >= 2559 Then
        mDocBudgetYear = mBudgetYear
   End If

   Call A2_GetInvoiceForRcp

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRefDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsRenter = New clsRenter
   Call OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType, mClsRenter)
   If mClsRenter Is Nothing Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mClsRenter.gRenterID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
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

Private Sub txtCPayAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnPayAmtChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCPayAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOPayAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnPayAmtChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOPayAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle

   If txtInvTotAmt.Text = "" Or txtInvTotAmt.Text = "-" Then GoTo BEFORE_EXIT
   Call ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDOcNO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not AccValidate_Lengh(txtRefDocNo.Text, "อ้างอิงใบแจ้งหนี้เลขที่", 1, 20, True) Then
      mLock.UnlockUI
      txtRefDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   Call A2_GetInvoiceForRcp

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle

   Set mClsRenter = New clsRenter
   txtRenterName.Text = ""
   txtRenterCode.tag = ""
   If txtInvTotAmt.Text = "" Or txtInvTotAmt.Text = "-" Then GoTo BEFORE_EXIT


   Call ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnPayAmtChange()
On Error GoTo ErrHandle

   If iMode <> Add Then
      txtW.Text = "-"
      txtV.Text = "-"
      txtc.Text = "-"
      txtO.Text = "-"
      txtS.Text = "-"
      txtNet.Text = "-"
      txtTot.Text = "-"
      txtVat.Text = "-"
      txtNetPayAmt.Text = Format_Money(StrToDbl(txtWPayAmt.Text) + StrToDbl(txtVPayAmt.Text) + _
                                       StrToDbl(txtCPayAmt.Text) + StrToDbl(txtOPayAmt.Text) + _
                                       StrToDbl(txtSPayAmt.Text))
      txtTotPayAmt.Text = Format_Money(StrToDbl(txtNetPayAmt.Text) + StrToDbl(txtVatPayAmt.Text))
      GoTo BEFORE_EXIT
   End If

   txtW.Text = Format_Money(StrToDbl(txtRemainWAmt.Text) - StrToDbl(txtWPayAmt.Text))
   txtV.Text = Format_Money(StrToDbl(txtRemainVAmt.Text) - StrToDbl(txtVPayAmt.Text))
   txtc.Text = Format_Money(StrToDbl(txtRemainCAmt.Text) - StrToDbl(txtCPayAmt.Text))
   txtO.Text = Format_Money(StrToDbl(txtRemainOAmt.Text) - StrToDbl(txtOPayAmt.Text))
   txtS.Text = Format_Money(StrToDbl(txtRemainSAmt.Text) - StrToDbl(txtSPayAmt.Text))
   txtVat.Text = Format_Money(StrToDbl(txtRemainVatAmt.Text) - StrToDbl(txtVatPayAmt.Text))
   txtNetPayAmt.Text = Format_Money(StrToDbl(txtWPayAmt.Text) + StrToDbl(txtVPayAmt.Text) + _
                                    StrToDbl(txtCPayAmt.Text) + StrToDbl(txtOPayAmt.Text) + _
                                    StrToDbl(txtSPayAmt.Text))
   txtTotPayAmt.Text = Format_Money(StrToDbl(txtNetPayAmt.Text) + StrToDbl(txtVatPayAmt.Text) - StrToDbl(txtDuesAmt.Text))

   txtNet.Text = Format_Money(StrToDbl(txtRemainNetAmt.Text) - StrToDbl(txtNetPayAmt.Text))
   txtTot.Text = Format_Money(StrToDbl(txtRemainTotAmt.Text) - StrToDbl(txtTotPayAmt.Text) - StrToDbl(txtDuesAmt.Text))


BEFORE_EXIT:
   txtTotCash.Text = txtTotPayAmt.Text
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnPayAmtChange")
   err.Raise gErrhandler.LastErrNo, "OnPayAmtChange", gErrhandler.LastErrMsg
End Sub

Private Sub OnGetRenter()
On Error GoTo ErrHandle

   If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, mClsRenter) Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mClsRenter.gRenterID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGetRenter")
   err.Raise gErrhandler.LastErrNo, "OnGetRenter", gErrhandler.LastErrMsg
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call OnGetRenter
   mLock.UnlockUI
   txtRenterCode.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSPayAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnPayAmtChange
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSPayAmt_Change")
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

   Call OnPayAmtChange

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

Private Sub txtVatPayAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnPayAmtChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtVatPayAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVPayAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnPayAmtChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtVPayAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVPayAmt_Click()
On Error GoTo ErrHandle
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVPayAmt_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtWPayAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnPayAmtChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtWPayAmt_Change")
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
   cboBookbankTF.listindex = -1
   cboBookbankBO.listindex = -1
   cboRvChequeType.listindex = -1
   cboRentMonth.listindex = -1
   chkInv.value = vbChecked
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
   cboBookbankTF.Clear
   cboBookbankBO.Clear
   cboRenterType.Clear
   cboRentMonth.Clear
   mHavePermissionBankTransf = bHavePermissionBankTransf

   Call InitComboRenterType(cboRenterType)

   Call CloneCGridArray(mArray, mArrayBank)
   Call CopyCombo(cbo, cboBank)
   Call LoadComboMonth(cboRentMonth)

   cboRvChequeType.Clear
   cboRvChequeType.AddItem "เช็คที่สั่งจ่ายคลัง"
   cboRvChequeType.AddItem "เช็คต่างธนาคาร / สาขา"

   If gUser.IsOrgCenter Then
      cboRvChequeType.AddItem "เงินโอน"
      Call LoadCboBookBank(cboBookbankTF, mArrayBookBankTF, "R", , False)
      cboBookbankTF.Clear
      For i = 1 To mArrayBookBankTF.ItemCount
         cboBookbankTF.AddItem mArrayBookBankTF(i, COL_BOOK_BANK.BOOK_BANK_DESCRIPTION)
      Next i

      Call LoadCboBookBank(cboBookbankBO, mArrayBookBankBO, "T", gUser.ORG_ID, False, False)
      cboBookbankBO.Clear
      For i = 1 To mArrayBookBankBO.ItemCount
         cboBookbankBO.AddItem mArrayBookBankBO(i, COL_BOOK_BANK.BOOK_BANK_DESCRIPTION)
      Next i

      If AutoSizeBox(cboBookbankTF, False) Then
'         GoTo BEFORE_EXIT
      End If

      If AutoSizeBox(cboBookbankBO, False) Then
'         GoTo BEFORE_EXIT
      End If
   Else
      Call LoadCboBookBank(cboBookbankBO, mArrayBookBankBO, "T", gUser.ORG_ID, False, False)
      cboBookbankBO.Clear
      For i = 1 To mArrayBookBankBO.ItemCount
         cboBookbankBO.AddItem mArrayBookBankBO(i, COL_BOOK_BANK.BOOK_BANK_DESCRIPTION)
      Next i

      If AutoSizeBox(cboBookbankBO, False) Then
         GoTo BEFORE_EXIT
      End If
   End If

   jrBudgetYear = GetBudgetYear(ThaiDate(mRcpDate))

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
   Set mArrayBookBankTF = New CgrdArray
   Set mArrayBookBankBO = New CgrdArray

   cboBookbankTF.Left = 1080
   cboBookbankTF.Top = 1590
   cboBookbankBO.Left = 1080
   cboBookbankBO.Top = 1590

   i = 0
   Call SetCtrlProperty(chkInv, i)

   Call SetSmartTextBoxProperty(txtRefDocNo, i, , , 20)
   Call SetCtrlProperty(cmdRefDocNo, i)
   Call SetCtrlProperty(cboRenterType, i)
   Call SetSmartTextBoxProperty(txtRenterCode, i, , , 5)
   Call SetCtrlProperty(cmdRenter, i)
   Call SetSmartTextBoxProperty(txtRenterName, i, True)
   Call SetSmartTextBoxProperty(txtWPayAmt, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtVPayAmt, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtCPayAmt, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtOPayAmt, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtSPayAmt, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtVatPayAmt, i, True, eCurrency)

   Call SetCtrlProperty(optCash, i)
   Call SetCtrlProperty(optCheqe, i)
   Call SetCtrlProperty(optTransfer, i)
   txtTotCash.TabIndex = i: i = i + 1: txtTotCash.InputStyle = eNormal: txtTotCash.alignment = vbRightJustify: txtTotCash.MaxLength = 0

   Call SetCtrlProperty(cboRvChequeType, i)
   Call SetCtrlProperty(cboBank, i)
   Call SetCtrlProperty(cboBookbankTF, i)
   Call SetCtrlProperty(cboBookbankBO, i)
   Call SetSmartTextBoxProperty(txtRvChequeBrance, i, , , 50)
   Call SetSmartTextBoxProperty(txtRvChequeNo, i, , eNumberOnly, 20, Align_Left)

   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetSmartTextBoxProperty(txtDuesAmt, i, , eCurrency)
'   txtDuesAmt.TabIndex = i: i = i + 1: txtDuesAmt.InputStyle = eNormal: txtDuesAmt.alignment = vbRightJustify: txtDuesAmt.MaxLength = 0
   Call SetSmartTextBoxProperty(txtDepenserName, i, , , 250)
   Call SetCtrlProperty(cboRentMonth, i)
   Call SetSmartTextBoxProperty(txtRentYear, i, , eNumberOnly, 4, Align_Center)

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
   Set mArrayBookBankTF = Nothing
   Set mArrayBookBankBO = Nothing
   Set mClsJourna = Nothing
   Set mClsRenter = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadControl")
   err.Raise gErrhandler.LastErrNo, "UnloadControl", gErrhandler.LastErrMsg
End Sub

Private Function RebineData(sout As Long) As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RebineDAta")
   err.Raise gErrhandler.LastErrNo, "RebineDAta", gErrhandler.LastErrMsg
End Function

Public Function Rebine(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   If Not A2_GetRentReceipt(rcode, pSASD) Then GoTo BEFORE_EXIT

   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function

Public Function AddVarInput(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle

  AddVarInput = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarInput")
   err.Raise gErrhandler.LastErrNo, "AddVarInput", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim enumErr As Enum_ErrorType

   If val(chkInv.value) <> 0 Then
      If Not AccValidate_Lengh(Trim$(txtRefDocNo.Text), "อ้างอิงใบแจ้งหนี้เลขที่", 1, 20, True) Then
         mLock.UnlockUI
         txtRefDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      If txtRefDocNo.tag = "" Then
         If Not A2_GetInvoiceForRcp Then
            mLock.UnlockUI
            txtRefDocNo.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If

      If Not AccValidate_Date_Compare(ThaiDate(mRcpDate), txtRefDocDate.Text, "วันที่(ใบเสร็จ) ", "วันที่แจ้งหนี้", DATECMP_LESSER) Then
         RaiseEvent InvlidPrecondition("mskDate")
         GoTo BEFORE_EXIT
      End If

      If Not Validate_amt(txtWPayAmt.Text, txtRemainWAmt.Text, "(รหัส W)", "(รหัส W)") Then
         mLock.UnlockUI
         txtWPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not Validate_amt(txtVPayAmt.Text, txtRemainVAmt.Text, "(รหัส V)", "(รหัส V)") Then
         mLock.UnlockUI
         txtVPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not Validate_amt(txtCPayAmt.Text, txtRemainCAmt.Text, "(รหัส C)", "(รหัส C)") Then
         mLock.UnlockUI
         txtCPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not Validate_amt(txtOPayAmt.Text, txtRemainOAmt.Text, "(รหัส O)", "(รหัส O)") Then
         mLock.UnlockUI
         txtOPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not Validate_amt(txtSPayAmt.Text, txtRemainSAmt.Text, "(รหัส S)", "(รหัส S)") Then
         mLock.UnlockUI
         txtSPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If

      If StrToDbl(txtRemainVatAmt.Text) > 0 Then
         If Not Validate_amt(txtVatPayAmt.Text, txtRemainVatAmt.Text, "(ภาษีมูลค่าเพิ่ม)", "(ภาษีมูลค่าเพิ่ม)") Then
            mLock.UnlockUI
            txtVatPayAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Not AccValidate_Renter_Ex(cboRenterType, txtRenterCode, txtRenterName, "ผู้เช่า", , enumErr, True) Then
         mLock.UnlockUI
         If enumErr = ERR_TYPE_FROM Then
            cboRenterType.SetFocus
         Else
            txtRenterCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If optCash.value Then GoTo NEXT_STEP

   If optCheqe.value Then
      If Not AccValidate_Lengh(cboRvChequeType.Text, "ประเภทเช็ค", 1, 250, True) Then
         mLock.UnlockUI
         If cboRvChequeType.Enabled Then cboRvChequeType.SetFocus
         GoTo BEFORE_EXIT
      End If

      If cboRvChequeType.listindex > 1 Then
         cboBookbankTF.listindex = GetListIndexByText(cboBookbankTF)
         If Not AccValidate_Lengh(cboBookbankTF.Text, "โอนเข้าบัญชี", 1, 250, True) Then
            mLock.UnlockUI
            cboBookbankTF.SetFocus
            GoTo BEFORE_EXIT
         End If

         If StrToDbl(txtDuesAmt.Text) > 0 Then
            If val(Unformat_Money(txtTotPayAmt.Text)) <= val(Unformat_Money(txtDuesAmt.Text)) Then
               MsgBox "ค่าธรรมเนียมธนาคารต้องไม่มากกว่าหรือเท่ากับจำนวนเงินที่ชำระ", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               txtDuesAmt.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If

      If cboRvChequeType.listindex < 2 Then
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
   ElseIf optTransfer.value Then
         cboBookbankBO.listindex = GetListIndexByText(cboBookbankBO)
         If Not AccValidate_Lengh(cboBookbankBO.Text, "โอนเข้าบัญชี", 1, 250, True) Then
            mLock.UnlockUI
            cboBookbankBO.SetFocus
            GoTo BEFORE_EXIT
         End If

         If StrToDbl(txtDuesAmt.Text) > 0 Then
            If val(Unformat_Money(txtTotPayAmt.Text)) <= val(Unformat_Money(txtDuesAmt.Text)) Then
               MsgBox "ค่าธรรมเนียมธนาคาร ต้องไม่มากกว่าหรือเท่ากับจำนวนเงินที่ชำระ", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               txtDuesAmt.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
   End If

NEXT_STEP:

   If GetRenterTypeCode(cboRenterType.Text) <> RENTER_TYPE_CODE_A And val(chkInv.value) = 0 Then
      If StrToDbl(txtWPayAmt.Text) > 0 Then
         MsgBox "ไม่สามารถชำระเงินรหัสงานตามหน้าที่ปกติ(W) ได้เนื่องจากผู้เช่าไม่ได้เป็นผู้เช่ากรมทางหลวง ", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         txtWPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If
      If StrToDbl(txtVPayAmt.Text) > 0 Then
         MsgBox "ไม่สามารถชำระเงินรหัสงานอื่นๆ ของกรมฯ(V) ได้เนื่องจากผู้เช่าไม่ได้เป็นผู้เช่ากรมทางหลวง ", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         txtVPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If
      If StrToDbl(txtCPayAmt.Text) > 0 Then
         MsgBox "ไม่สามารถชำระเงินรหัสงานฉุกเฉิน/สาธารณะ(C) ได้เนื่องจากผู้เช่าไม่ได้เป็นผู้เช่ากรมทางหลวง ", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         txtCPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If GetRenterTypeCode(cboRenterType.Text) = RENTER_TYPE_CODE_A And val(chkInv.value) = 0 Then
      If StrToDbl(txtOPayAmt.Text) > 0 Then
         MsgBox "ไม่สามารถชำระเงินรหัสงานนอกกรมฯ(O) ได้เนื่องจากผู้เช่าเป็นผู้เช่ากรมทางหลวง ", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         txtWPayAmt.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If GetRenterTypeCode(cboRenterType.Text) = RENTER_TYPE_CODE_A And val(chkInv.value) = 0 Then
      If StrToDbl(txtCPayAmt.Text) > 0 Then
         If StrToDbl(txtWPayAmt.Text) > 0 Then
            MsgBox "ไม่สามารถบันทึกงานตามหน้าที่ปกติ(W) ได้เนื่องจากงานฉุกเฉิน/สาธารณะ(C) สามารถชำระคู่กับรองานทุกกรณี (S) เท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            txtWPayAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
         If StrToDbl(txtVPayAmt.Text) > 0 Then
            MsgBox "ไม่สามารถบันทึกงานอื่นๆ ของกรมฯ(V) ได้เนื่องจากงานฉุกเฉิน/สาธารณะ(C) สามารถชำระคู่กับรองานทุกกรณี (S) เท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            txtWPayAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If

      If StrToDbl(txtWPayAmt.Text) > 0 Then
         If StrToDbl(txtVPayAmt.Text) > 0 Then
            MsgBox "ไม่สามารถบันทึกงานอื่นๆ ของกรมฯ(V) ได้เนื่องจากงานตามหน้าที่ปกติ(W) สามารถชำระคู่กับรองานทุกกรณี (S) เท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            txtWPayAmt.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If StrToDbl(txtTotPayAmt.Text) <= 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนเงินที่ชำระทั้งสิ้น"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If StrToDbl(txtRemainWAmt.Text) > 0 Then
         txtWPayAmt.SetFocus
      ElseIf StrToDbl(txtRemainVAmt.Text) > 0 Then
         txtVPayAmt.SetFocus
      ElseIf StrToDbl(txtRemainCAmt.Text) > 0 Then
         txtCPayAmt.SetFocus
      ElseIf StrToDbl(txtRemainOAmt.Text) > 0 Then
         txtOPayAmt.SetFocus
      ElseIf StrToDbl(txtRemainSAmt.Text) > 0 Then
         txtSPayAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtDepenserName.Text, "ได้รับเงินจาก", 1, 250, True) Then
      mLock.UnlockUI
      txtDepenserName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboRentMonth.Text = "" And cboRentMonth.Enabled = True Then
      MsgBox GetMsg(Missing_Data, "ค่าเช่าเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      cboRentMonth.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtRentYear.Text = "" And txtRentYear.Enabled = True Then
      MsgBox GetMsg(Missing_Data, "ปี .พ.ศ."), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtRentYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If (StrToDbl(txtTotPayAmt.Text) + StrToDbl(txtDuesAmt.Text)) < StrToDbl(txtRemainTotAmt.Text) And StrToDbl(txtRemainTotAmt.Text) > 0 Then
      If MsgBox("จำนวนเงินที่ชำระทั้งสิ้น น้อยกว่าจำนวนเงินที่ค้างชำระ ต้องการบันทึกหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         mLock.UnlockUI
         If StrToDbl(txtRemainWAmt.Text) > 0 Then
            txtWPayAmt.SetFocus
         ElseIf StrToDbl(txtRemainVAmt.Text) > 0 Then
            txtVPayAmt.SetFocus
         ElseIf StrToDbl(txtRemainCAmt.Text) > 0 Then
            txtCPayAmt.SetFocus
         ElseIf StrToDbl(txtRemainOAmt.Text) > 0 Then
            txtOPayAmt.SetFocus
         ElseIf StrToDbl(txtRemainSAmt.Text) > 0 Then
            txtSPayAmt.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function Validate_amt(payAmt As String, remainAmt As String, paycaption As String, remaincaption As String) As Boolean
On Error GoTo ErrHandle

   If StrToDbl(payAmt) > StrToDbl(remainAmt) Then
      If StrToDbl(remainAmt) > 0 Then
         Call GetResMsg(0, "จำนวนเงินที่ชำระ" & paycaption & " ต้องมีค่าน้อยกว่าหรือเท่ากับ จำนวนเงินที่ค้างชำระ" & remaincaption, , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, "ไม่สามารถชำระเงินค่าเช่า" & paycaption & "ได้ เนื่องจากไม่มียอดค้างชำระ" & paycaption, , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      GoTo BEFORE_EXIT
   End If

   Validate_amt = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_amt")
   err.Raise gErrhandler.LastErrNo, "Validate_amt", gErrhandler.LastErrMsg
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

Private Sub OnOptMoneyTypeChange(bVal As Boolean)
On Error GoTo ErrHandle
Dim sColor As String
   If optCash.value Then
      sColor = vbBlack
   ElseIf optCheqe.value Then
      sColor = &HFF0000
   ElseIf optTransfer Then
      sColor = vbBlack
   End If

   lblRvChequeBrance.ForeColor = sColor
   lblDate.ForeColor = sColor
   lblRvChequeType.ForeColor = sColor
   lblBank.ForeColor = sColor
   lblRvChequeNo.ForeColor = sColor
   lblDate.ForeColor = sColor

   If optCheqe.value Then
      If gUser.IsOrgCenter And cboRvChequeType.listindex = 2 Then
         lblBookBank.ForeColor = &HFF0000
      Else
         lblBookBank.ForeColor = &H80000012
      End If
      cboBookbankTF.Locked = False
      cboBookbankTF.Visible = True

      cboBookbankBO.Locked = True
      cboBookbankBO.Visible = False
   ElseIf optTransfer.value Then
      lblBookBank.ForeColor = &HFF0000
      cboBookbankTF.Locked = True
      cboBookbankTF.Visible = False

      cboBookbankBO.Locked = False
      cboBookbankBO.Visible = True
   Else
      lblBookBank.ForeColor = vbBlack
      cboBookbankTF.Locked = False
      cboBookbankTF.Visible = True

      cboBookbankBO.Locked = True
      cboBookbankBO.Visible = False
   End If

   cboBookbankBO.Enabled = bVal And optTransfer.value
   txtDuesAmt.Enabled = bVal And (optCheqe.value Or optTransfer.value)

   bVal = optCheqe.value And bVal

   cboRvChequeType.Enabled = bVal
   cboBank.Enabled = bVal
   cboBookbankTF.Enabled = bVal
   txtRvChequeBrance.Locked = Not bVal
   txtRvChequeNo.Locked = Not bVal
   mskDate.Enabled = bVal
   cmdDate.Enabled = bVal

   Call CLearCashField
   Call CLearChequeField
   Call CLearTransferField
   Call OnRvChequeTypeChange
   Call OnPayAmtChange

BEFORE_EXIT:
      Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptMoneyTypeChange")
   err.Raise gErrhandler.LastErrNo, "OnOptMoneyTypeChange", gErrhandler.LastErrMsg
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
   txtTotCash.Text = ""
   cboRvChequeType.listindex = -1
   cboBank.listindex = -1
   cboBookbankTF.listindex = -1
   txtRvChequeBrance.Text = ""
   txtRvChequeNo.Text = ""
   mskDate.Text = ClearMskEd(mskDate)
   txtDuesAmt.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearChequeField")
   err.Raise gErrhandler.LastErrNo, "CLearChequeField", gErrhandler.LastErrMsg
End Sub

Private Sub CLearTransferField()
On Error GoTo ErrHandle
   txtTotCash.Text = ""
   cboBookbankBO.listindex = -1
   txtDuesAmt.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearChequeField")
   err.Raise gErrhandler.LastErrNo, "CLearChequeField", gErrhandler.LastErrMsg
End Sub

Private Function A2_GetInvoiceForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim eofMsg As String
   Dim sRentMonth As String
   Dim sRentYear As String

   eofMsg = "ใบแจ้งหนี้เลขที่ " & txtRefDocNo.Text
   If gUser.ORG_CENTER = "Y" Then
      If mRevenueTypeId = "1" Then
         eofMsg = eofMsg & " ที่เป็นของงานบำรุง"
      ElseIf mRevenueTypeId = "2" Then
         eofMsg = eofMsg & " ที่เป็นของงานก่อสร้าง"
      End If
   End If

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mDocBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtRefDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_GetInvoiceForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , eofMsg) Then GoTo BEFORE_EXIT

   Call OnChkInvChange(True)
   txtRefDocNo.Text = gSaSc.SASDGetValue(rcode, "REF_DOC_NO")
   If gSaSc.SASDGetValue(rcode, "INV_ID") <> "" Then
      txtRefDocNo.tag = gSaSc.SASDGetValue(rcode, "INV_ID")
   ElseIf gSaSc.SASDGetValue(rcode, "DCC_ID") <> "" Then
      txtRefDocNo.tag = gSaSc.SASDGetValue(rcode, "DCC_ID")
   End If

   mRefDocType = gSaSc.SASDGetValue(rcode, "REF_DOC_TYPE")
   cboRenterType.Text = GetRenterTypeDesc(gSaSc.SASDGetValue(rcode, "RENTER_TYPE"))
   txtRenterCode.Text = gSaSc.SASDGetValue(rcode, "RENTER_CODE")
   txtRenterCode.tag = gSaSc.SASDGetValue(rcode, "RENTER_ID")
   txtRenterName.Text = gSaSc.SASDGetValue(rcode, "RENTER_NAME")
   txtRefDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "REF_DOC_DATE"))
   txtRefRenterName.Text = txtRenterCode.Text & " " & txtRenterName.Text

   txtWSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "W_SEQ_NO"), 0)
   txtCSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "C_SEQ_NO"), 0)
   txtVSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "V_SEQ_NO"), 0)
   txtOSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "O_SEQ_NO"), 0)
   txtSSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "S_SEQ_NO"), 0)
   txtInvWAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_W_AMT"))
   txtInvCAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_C_AMT"))
   txtInvVAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_V_AMT"))
   txtInvOAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_O_AMT"))
   txtInvSAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_S_AMT"))
   txtInvVatAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_VAT_AMT"))
   txtInvNewAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_NET_AMT"))
'   txtInvTotAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "VAT_AMT"))
   txtInvTotAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_TOT_AMT"))
   txtRemainWAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_W_AMT"))
   txtRemainCAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_C_AMT"))
   txtRemainVAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_V_AMT"))
   txtRemainOAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_O_AMT"))
   txtRemainSAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_S_AMT"))
   txtRemainNetAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_NET_AMT"))
   txtRemainVatAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_VAT_AMT"))
   txtRemainTotAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_TOT_AMT"))

   sRentMonth = gSaSc.SASDGetValue(rcode, "RENT_MONTH")
   sRentYear = gSaSc.SASDGetValue(rcode, "RENT_YEAR")
   If sRentMonth <> "" Then
      cboRentMonth.Text = LongMonthTH(val(sRentMonth))
   End If
   txtRentYear.Text = sRentYear
   txtInvBudgetYear.Text = gSaSc.SASDGetValue(rcode, "INV_BUDGET_YEAR")

   If StrToDbl(txtRemainVatAmt.Text) > 0 Then
      txtVatPayAmt.Enabled = iMode = Add
   Else
      txtVatPayAmt.Enabled = False
   End If

   If sRentMonth = "" Then cboRentMonth.Enabled = True
   If sRentYear = "" Then txtRentYear.Enabled = True

   Call OnPayAmtChange

   A2_GetInvoiceForRcp = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetInvoiceForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_GetInvoiceForRcp", gErrhandler.LastErrMsg
End Function

Private Function A2_GetRentReceipt(ByRef rcode As Long, ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim rvChqType As String
   Dim refDocNo As String
   Dim bankName As String
   Dim rentMonth As String
   Dim strBookBankFmt As String

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetRentReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   mRCode = rcode
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   refDocNo = gSaSc.SASDGetValue(rcode, "REF_DOC_NO")

   If refDocNo = "" Then
      chkInv.value = vbUnchecked
   Else
      chkInv.value = vbChecked
   End If

   txtRefDocNo.Text = refDocNo
   txtRefDocNo.tag = gSaSc.SASDGetValue(rcode, "REF_DOC_ID")
   mRefDocType = gSaSc.SASDGetValue(rcode, "REF_DOC_TYPE")

   mBudgetYear = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
   mOrgID = gSaSc.SASDGetValue(rcode, "ORG_ID")
   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
   mDepenserName = gSaSc.SASDGetValue(rcode, "DISPENSER_NAME")
   mSendFlag = gSaSc.SASDGetValue(rcode, "SEND_FLAG")

   txtNetPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_AMT"))
   txtVatPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RCP_VAT_AMT"))
   txtNetPayAmt.Text = Format_Money(StrToDbl(txtNetPayAmt.Text) + StrToDbl(txtVatPayAmt.Text))

   cboRenterType.Text = GetRenterTypeDesc(gSaSc.SASDGetValue(rcode, "RENTER_TYPE"))
   txtRenterCode.Text = gSaSc.SASDGetValue(rcode, "RENTER_CODE")
   txtRenterName.Text = gSaSc.SASDGetValue(rcode, "RENTER_NAME")

   txtRefDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "REF_DOC_DATE"))
   txtRefRenterName.Text = txtRenterCode.Text & " " & txtRenterName.Text

   txtWSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "W_SEQ_NO"), 0)
   txtCSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "C_SEQ_NO"), 0)
   txtVSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "V_SEQ_NO"), 0)
   txtOSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "O_SEQ_NO"), 0)
   txtSSeqNo.Text = Format_Money(gSaSc.SASDGetValue(rcode, "S_SEQ_NO"), 0)
   txtInvWAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_W_AMT"))
   txtInvCAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_C_AMT"))
   txtInvVAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_V_AMT"))
   txtInvOAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_O_AMT"))
   txtInvSAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_S_AMT"))
   txtInvNewAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_NET_AMT"))
   txtInvVatAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_VAT_AMT"))
   txtInvTotAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "INV_TOT_AMT"))
   txtRemainWAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_W_AMT"))
   txtRemainCAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_C_AMT"))
   txtRemainVAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_V_AMT"))
   txtRemainOAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_O_AMT"))
   txtRemainSAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_S_AMT"))
   txtRemainNetAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_NET_AMT"))
   txtRemainVatAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_VAT_AMT"))
   txtRemainTotAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "REMAIN_TOT_AMT"))

   txtWPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "W_PAY_AMT"))
   txtVPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "V_PAY_AMT"))
   txtCPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "C_PAY_AMT"))
   txtOPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "O_PAY_AMT"))
   txtSPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "S_PAY_AMT"))
   txtVatPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "VAT_PAY_AMT"))
   txtNetPayAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "NET_PAY_AMT"))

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
      Call CLearCashField
      Call CLearTransferField
   ElseIf mPayType = "BO" Then
      optTransfer.value = True
      Call CLearCashField
      Call CLearChequeField
   End If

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

   Dim strBookBankName As String
   Dim strBookBankNo As String
   Dim strDepositExcqID As String

   If gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID") <> "" Then
      txtDuesAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "DUES_AMT"))

      If mPayType = "TF" Then
         Row = mArrayBookBankTF.FindPattern(COL_BOOK_BANK.BOOK_BANK_ID, gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID"))
         strBookBankName = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NAME")
         strBookBankNo = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NO")
         strDepositExcqID = gSaSc.SASDGetValue(rcode, "DEPOSIT_EXCQ_ID")

         strBookBankFmt = strBookBankName & " " & "(" & Format_BookBankNo(IIf(strBookBankNo = "", strDepositExcqID, strBookBankNo)) & ")"

         cboBookbankTF.Text = strBookBankFmt
         cboBookbankTF.listindex = GetListIndexByText(cboBookbankTF)
      Else
         cboBookbankTF.listindex = -1
      End If

      If mPayType = "BO" Then
         Row = mArrayBookBankBO.FindPattern(COL_BOOK_BANK.BOOK_BANK_ID, gSaSc.SASDGetValue(rcode, "BOOK_BANK_ID"))
         strBookBankName = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NAME")
         strBookBankNo = gSaSc.SASDGetValue(rcode, "BOOK_BANK_NO")
         strDepositExcqID = gSaSc.SASDGetValue(rcode, "DEPOSIT_EXCQ_ID")

         strBookBankFmt = strBookBankName & " " & "(" & Format_BookBankNo(IIf(strBookBankNo = "", strDepositExcqID, strBookBankNo)) & ")"

         cboBookbankBO.Text = strBookBankFmt
         cboBookbankBO.listindex = GetListIndexByText(cboBookbankBO)
      Else
         cboBookbankBO.listindex = -1
      End If
   Else
      cboBookbankTF.listindex = -1
      cboBookbankBO.listindex = -1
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

   rentMonth = gSaSc.SASDGetValue(rcode, "RENT_MONTH")
   If rentMonth <> "" Then
        cboRentMonth.Text = LongMonthTH(val(rentMonth))
   End If
   txtRentYear.Text = gSaSc.SASDGetValue(rcode, "RENT_YEAR")
   txtInvBudgetYear.Text = gSaSc.SASDGetValue(rcode, "INV_BUDGET_YEAR")

   Call OnPayAmtChange

   txtDepenserName.Text = mDepenserName

   A2_GetRentReceipt = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetRentReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_GetRentReceipt", gErrhandler.LastErrMsg
End Function

Private Function AddVar_Ins(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sPayType As String
   Dim sRvChequeType As String
   Dim sRentMonth As String
   'รูปแบบการชำระ
   'CS = เงินสด
   'CQ = เช็ค
   'TF = เงินโอน
   'BO = โอนเงิน KTB Corp. Online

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

   'Input Header เอาไว้ส่งให้ function acc_insert_receipt
   cboBank.listindex = GetListIndexByText(cboBank)
   cboBookbankTF.listindex = GetListIndexByText(cboBookbankTF)
   cboBookbankBO.listindex = GetListIndexByText(cboBookbankBO)

   Call GetIndexOfCboMonth(cboRentMonth, sRentMonth)

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", mRcpNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtNetPayAmt.Text)) Then GoTo BEFORE_EXIT
   If sPayType = "TF" Then
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBankTF(cboBookbankTF.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   ElseIf sPayType = "BO" Then
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBankBO(cboBookbankBO.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "RCP_VAT_AMT", Unformat_Money(txtVatPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   'Input Cheque
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_TYPE", sRvChequeType) Then GoTo BEFORE_EXIT
   If sPayType = "CQ" Then
      If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_NO", Trim$(txtRvChequeNo.Text)) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RV_CHEQUE_BRANCE", Trim$(txtRvChequeBrance.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", Unformat_Money(Trim$(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_TYPE", IIf(val(chkInv.value) = 0, "NO", mRefDocType)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_ID", txtRefDocNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "W_PAY_AMY", Unformat_Money(txtWPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "V_PAY_AMT", Unformat_Money(txtVPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "C_PAY_AMT", Unformat_Money(txtCPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "O_PAY_AMT", Unformat_Money(txtOPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "S_PAY_AMT", Unformat_Money(txtSPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "VAT_PAY_AMT", Unformat_Money(txtVatPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPENSER_NAME", Trim$(txtDepenserName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FINE_PAY_AMT", "0.00") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", txtRenterCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH", sRentMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR", Trim$(txtRentYear.Text)) Then GoTo BEFORE_EXIT

   If Not mClsJourna.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT

   AddVar_Ins = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Ins")
   err.Raise gErrhandler.LastErrNo, "AddVar_Ins", gErrhandler.LastErrMsg
End Function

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

   jrBudgetYear = GetBudgetYear(ThaiDate(mRcpDate))

   Set mClsJourna = New clsAccJournal

   Call mClsJourna.Initialize(A2_LstReceiptJR)
   Call mClsJourna.AddHeader(jrBudgetYear, gUser.ORG_ID, mRcpDate, "", "EF18")

   pSASD = gSaSc.SASDAlloc
   cboBookbankTF.listindex = GetListIndexByText(cboBookbankTF)
   cboBookbankBO.listindex = GetListIndexByText(cboBookbankBO)

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LST_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DEPENSER_NAME", Trim$(txtDepenserName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim$(txtRefDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE", mRcpDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT", Unformat_Money(txtTotPayAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", jrBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DUES_AMT", Unformat_Money(Trim$(txtDuesAmt.Text))) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "PAY_TYPE", sPayType) Then GoTo BEFORE_EXIT
   If sPayType = "TF" Then
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBankTF(cboBookbankTF.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   End If

   If sPayType = "BO" Then
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", mArrayBookBankBO(cboBookbankBO.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   End If

   If Trim$(txtRefDocDate.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(Trim$(txtRefDocDate.Text))) Then GoTo BEFORE_EXIT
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

Public Function A2_InsRentReceipt(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim rcode As Long

   If Not ShowLookUPAcc Then GoTo BEFORE_EXIT
   If Not AddVar_Ins(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsRentReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   mRcpNo = gSaSc.SASDGetValue(rcode, "RCP_NO")

   A2_InsRentReceipt = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsRentReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_InsRentReceipt", gErrhandler.LastErrMsg
End Function

Public Function OnListWarning(refDocNo As String) As Boolean
On Error GoTo ErrHandle

   Call SetMode(Add)
   txtRefDocNo.Text = refDocNo
   Call A2_GetInvoiceForRcp

   OnListWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnListWarning")
   err.Raise gErrhandler.LastErrNo, "OnListWarning", gErrhandler.LastErrMsg
End Function


