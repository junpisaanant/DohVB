VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS709 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7575
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7575
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10455
      TabIndex        =   6
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "ตรวจรับ"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExcept 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   1290
      TabIndex        =   2
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   4
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   2445
      TabIndex        =   3
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Frame mskCONSIGNEE_DATE 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   7
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3645
         Index           =   0
         Left            =   120
         TabIndex        =   52
         Top             =   2550
         Width           =   11415
         Begin GridEX20.GridEX grdData 
            Height          =   3240
            Left            =   150
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   270
            Width           =   11055
            _ExtentX        =   19500
            _ExtentY        =   5715
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            ColumnsCount    =   7
            Column(1)       =   "frmEMSS709.frx":0000
            Column(2)       =   "frmEMSS709.frx":0168
            Column(3)       =   "frmEMSS709.frx":02B0
            Column(4)       =   "frmEMSS709.frx":0400
            Column(5)       =   "frmEMSS709.frx":0570
            Column(6)       =   "frmEMSS709.frx":06C4
            Column(7)       =   "frmEMSS709.frx":07E8
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS709.frx":0928
            FormatStyle(2)  =   "frmEMSS709.frx":0A84
            FormatStyle(3)  =   "frmEMSS709.frx":0B34
            FormatStyle(4)  =   "frmEMSS709.frx":0BE8
            FormatStyle(5)  =   "frmEMSS709.frx":0CC0
            FormatStyle(6)  =   "frmEMSS709.frx":0D78
            ImageCount      =   0
            PrinterProperties=   "frmEMSS709.frx":0E58
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3645
         Index           =   2
         Left            =   120
         TabIndex        =   55
         Top             =   2550
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   7430
            Picture         =   "frmEMSS709.frx":1030
            Style           =   1  'Graphical
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   1800
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   2510
            Picture         =   "frmEMSS709.frx":1730
            Style           =   1  'Graphical
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   1785
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   6
            Left            =   1410
            TabIndex        =   58
            Top             =   1785
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtStorePosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   59
            Top             =   1425
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtHeadStorePosition 
            Height          =   315
            Left            =   6330
            TabIndex        =   60
            Top             =   1440
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   7
            Left            =   6330
            TabIndex        =   61
            Top             =   1800
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboStoreName 
            Height          =   315
            Left            =   1410
            TabIndex        =   62
            Top             =   1080
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboHeadStoreName 
            Height          =   315
            Left            =   6330
            TabIndex        =   63
            Top             =   1080
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label lblHeadStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9120
            TabIndex        =   71
            Top             =   1095
            Width           =   810
         End
         Begin VB.Label lblHeadStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5670
            TabIndex        =   70
            Top             =   1440
            Width           =   600
         End
         Begin VB.Label lblHeadStoreSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5910
            TabIndex        =   69
            Top             =   1095
            Width           =   360
         End
         Begin VB.Label lblHeadStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5955
            TabIndex        =   68
            Top             =   1800
            Width           =   315
         End
         Begin VB.Label lblStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1005
            TabIndex        =   67
            Top             =   1785
            Width           =   315
         End
         Begin VB.Label lblStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   66
            Top             =   1425
            Width           =   600
         End
         Begin VB.Label lblStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4230
            TabIndex        =   65
            Top             =   1095
            Width           =   960
         End
         Begin VB.Label lblStoreSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   960
            TabIndex        =   64
            Top             =   1095
            Width           =   360
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3645
         Index           =   1
         Left            =   120
         TabIndex        =   72
         Top             =   2550
         Width           =   11415
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   8150
            Picture         =   "frmEMSS709.frx":1E30
            Style           =   1  'Graphical
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   2100
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   8150
            Picture         =   "frmEMSS709.frx":2530
            Style           =   1  'Graphical
            TabIndex        =   76
            TabStop         =   0   'False
            Top             =   945
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   2510
            Picture         =   "frmEMSS709.frx":2C30
            Style           =   1  'Graphical
            TabIndex        =   75
            TabStop         =   0   'False
            Top             =   3210
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   2510
            Picture         =   "frmEMSS709.frx":3330
            Style           =   1  'Graphical
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   2070
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   2510
            Picture         =   "frmEMSS709.frx":3A30
            Style           =   1  'Graphical
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   945
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   1410
            TabIndex        =   78
            Top             =   945
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAuditPosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   79
            Top             =   585
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtAccPosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   80
            Top             =   1710
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   1410
            TabIndex        =   81
            Top             =   2070
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSenderPosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   82
            Top             =   2850
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   1410
            TabIndex        =   83
            Top             =   3210
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprPosition 
            Height          =   315
            Left            =   7050
            TabIndex        =   84
            Top             =   585
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   4
            Left            =   7050
            TabIndex        =   85
            Top             =   945
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtHeadOffPosition 
            Height          =   315
            Left            =   7065
            TabIndex        =   86
            Top             =   1740
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   5
            Left            =   7065
            TabIndex        =   87
            Top             =   2100
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboAuditName 
            Height          =   315
            Left            =   1410
            TabIndex        =   88
            Top             =   240
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboAccName 
            Height          =   315
            Left            =   1410
            TabIndex        =   89
            Top             =   1350
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboSenderName 
            Height          =   315
            Left            =   1410
            TabIndex        =   90
            Top             =   2490
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboApprName 
            Height          =   315
            Left            =   7020
            TabIndex        =   91
            Top             =   240
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboHeadOffName 
            Height          =   315
            Left            =   7050
            TabIndex        =   92
            Top             =   1380
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label lblHeadOffDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6690
            TabIndex        =   112
            Top             =   2100
            Width           =   315
         End
         Begin VB.Label lblHeadOffSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6645
            TabIndex        =   111
            Top             =   1455
            Width           =   360
         End
         Begin VB.Label lblHeadOffPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6405
            TabIndex        =   110
            Top             =   1740
            Width           =   600
         End
         Begin VB.Label lblHeadOff 
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้า ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   9810
            TabIndex        =   109
            Top             =   1335
            Width           =   1290
         End
         Begin VB.Label lblAppr 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9810
            TabIndex        =   108
            Top             =   300
            Width           =   525
         End
         Begin VB.Label lblApprPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6390
            TabIndex        =   107
            Top             =   585
            Width           =   600
         End
         Begin VB.Label lblApprSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6630
            TabIndex        =   106
            Top             =   300
            Width           =   360
         End
         Begin VB.Label lblApprDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6675
            TabIndex        =   105
            Top             =   945
            Width           =   315
         End
         Begin VB.Label lblSender 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   104
            Top             =   2565
            Width           =   570
         End
         Begin VB.Label lblSenderPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   103
            Top             =   2850
            Width           =   600
         End
         Begin VB.Label lblSenderSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   102
            Top             =   2565
            Width           =   360
         End
         Begin VB.Label lblSendDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   101
            Top             =   3210
            Width           =   315
         End
         Begin VB.Label lblAcc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   100
            Top             =   1425
            Width           =   885
         End
         Begin VB.Label lblAccPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   99
            Top             =   1710
            Width           =   600
         End
         Begin VB.Label lblAccSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   98
            Top             =   1410
            Width           =   360
         End
         Begin VB.Label lblAccDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   97
            Top             =   2070
            Width           =   315
         End
         Begin VB.Label lblAuditDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   96
            Top             =   945
            Width           =   315
         End
         Begin VB.Label lblAuditPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   95
            Top             =   585
            Width           =   600
         End
         Begin VB.Label lblAudit 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   94
            Top             =   300
            Width           =   780
         End
         Begin VB.Label lblAuditSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   93
            Top             =   300
            Width           =   360
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   9240
         Style           =   1  'Graphical
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   270
         Width           =   365
      End
      Begin VB.CommandButton cmdView1 
         Caption         =   "..."
         Height          =   315
         Left            =   4040
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   277
         Width           =   365
      End
      Begin EMS.SmartTextBox txtDOC_NO 
         Height          =   315
         Left            =   1980
         TabIndex        =   0
         Top             =   270
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtUPDATE_DATETIME 
         Height          =   315
         Left            =   9180
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtUPDATE_USER 
         Height          =   315
         Left            =   6300
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCREATE_DATETIME 
         Height          =   315
         Left            =   3210
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCREATE_USER 
         Height          =   315
         Left            =   600
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtDOC_DATE 
         Height          =   315
         Left            =   4875
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   270
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtFROM_ORG_CODE_NAME 
         Height          =   315
         Left            =   1680
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   990
         Width           =   4170
         _ExtentX        =   7355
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
      Begin EMS.SmartTextBox txtTO_ORG_CODE_NAME 
         Height          =   315
         Left            =   1680
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1350
         Width           =   4170
         _ExtentX        =   7355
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
      Begin EMS.SmartTextBox txtPAYMENT_PERIOD 
         Height          =   315
         Left            =   6360
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   270
         Width           =   270
         _ExtentX        =   476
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
      Begin EMS.SmartTextBox txtF020_NO 
         Height          =   315
         Left            =   1980
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   630
         Width           =   2025
         _ExtentX        =   3572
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
      Begin EMS.SmartTextBox txtF020_DATE 
         Height          =   315
         Left            =   4875
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   630
         Width           =   975
         _ExtentX        =   1720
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
      Begin EMS.SmartTextBox txtF128_NO 
         Height          =   315
         Left            =   7710
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   630
         Width           =   2115
         _ExtentX        =   3731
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
      Begin EMS.SmartTextBox txtF128_DATE 
         Height          =   315
         Left            =   10500
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   630
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox txtREF_DOC_NO 
         Height          =   315
         Left            =   7710
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   990
         Width           =   2115
         _ExtentX        =   3731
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
      Begin EMS.SmartTextBox txtREF_DOC_DATE 
         Height          =   315
         Left            =   10500
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   990
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox txtINV_DOC_NO 
         Height          =   315
         Left            =   7710
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   1350
         Width           =   2115
         _ExtentX        =   3731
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
      Begin EMS.SmartTextBox txtINV_DOC_DATE 
         Height          =   315
         Left            =   10500
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1350
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox txtSUPPLIER_NAME 
         Height          =   315
         Left            =   7710
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   1710
         Width           =   3810
         _ExtentX        =   6720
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
      Begin EMS.SmartTextBox txtREMARK 
         Height          =   315
         Left            =   1680
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   1710
         Width           =   4170
         _ExtentX        =   7355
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
      Begin EMS.SmartTextBox txtBUDGET_YEAR 
         Height          =   315
         Left            =   6660
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   270
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtTRANS_JOURNAL_DATETIME 
         Height          =   315
         Left            =   10500
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   270
         Width           =   1035
         _ExtentX        =   1826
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   8160
         TabIndex        =   50
         Top             =   270
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   120
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   2190
         Width           =   4245
         _ExtentX        =   7488
         _ExtentY        =   661
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่บันทึก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9705
         TabIndex        =   49
         Top             =   330
         Width           =   750
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   960
         TabIndex        =   46
         Top             =   1770
         Width           =   675
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่รับโอน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7350
         TabIndex        =   44
         Top             =   330
         Width           =   795
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบเบิกข้ามศูนย์ฯเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   390
         TabIndex        =   43
         Top             =   690
         Width           =   1545
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4515
         TabIndex        =   42
         Top             =   690
         Width           =   315
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบสั่งซื้อ / จ้าง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6345
         TabIndex        =   41
         Top             =   690
         Width           =   1320
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10125
         TabIndex        =   40
         Top             =   690
         Width           =   315
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสารอื่น"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6570
         TabIndex        =   39
         Top             =   1050
         Width           =   1095
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10125
         TabIndex        =   38
         Top             =   1050
         Width           =   315
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบส่งของผู้ขาย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6315
         TabIndex        =   37
         Top             =   1410
         Width           =   1350
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10125
         TabIndex        =   36
         Top             =   1410
         Width           =   315
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้ขาย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7095
         TabIndex        =   35
         Top             =   1770
         Width           =   570
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6045
         TabIndex        =   24
         Top             =   330
         Width           =   270
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   195
         TabIndex        =   22
         Top             =   1410
         Width           =   1440
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   20
         Top             =   1050
         Width           =   1530
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4515
         TabIndex        =   18
         Top             =   330
         Width           =   315
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบโอนย้ายเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   810
         TabIndex        =   16
         Top             =   300
         Width           =   1125
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5595
         TabIndex        =   15
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8235
         TabIndex        =   14
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2535
         TabIndex        =   13
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   6300
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   5
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS709"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS709"
Private Const FORM_TITLE = "การตรวจรับอะไหล่ จากการโอน"
Private Const SCREEN_ID = "EMSS709"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Private lost_focus_doc_no As String
Private mOld_Doc_no As String

Private mCGridEx As CGridEX
Private mCArray As CGrdArray

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private Const CONST_COL_COUNT = 7

Private Const CONST_NO = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_SHORT_NAME = 2
Private Const CONST_MAKE_CODE = 3
Private Const CONST_PART_CODE = 4
Private Const CONST_PART_NAME = 5
Private Const CONST_PRICE = 6

Private Const C_QUANTITY = 10
Private Const C_UNIT_SHORT_NAME = 9
Private Const C_MAKE_CODE = 5
Private Const C_PART_CODE = 2
Private Const C_PART_NAME = 3
Private Const C_PRICE = 11

Private Type TypeInput_Stack
   trans_id As String
   TranType As String
   FLAG_REC As String
   DOC_NO As String
   doc_date As String
   PAYMENT_PERIOD As String
   F020_NO As String
   F020_DATE As String
   F128_NO As String
   F128_DATE As String
   REF_DOC_NO As String
   REF_DOC_DATE As String
   INV_DOC_NO As String
   INV_DOC_DATE As String
   SUPPLIER_NAME As String
   Remark As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
   FROM_ORG_CODE As String
   FROM_ORG_NAME As String
   TO_ORG_CODE As String
   TO_ORG_NAME As String
   '
   QUANTITY As String
   UNIT_SHORT_NAME As String
   make_code As String
   PART_CODE As String
   PART_NAME As String
   PRICE As String
End Type
Private m709 As TypeInput_Stack
Private Oldm709 As TypeInput_Stack

Private mSERVICE_OPTION As String
Private ScreenMode As String
Private OldmskDate As String
Private mDocNo As String
Private mTransType As String
Private mFlagFrom753 As Boolean
Private mFlagRecNotO As Boolean

Public Property Let DocNo(DOC_NO As String)
   mDocNo = DOC_NO
End Property

Public Property Let TransType(trans_type As String)
   mTransType = trans_type
End Property

Public Property Let FlagFrom753(flag As Boolean)
   mFlagFrom753 = flag
End Property


Private Sub cmdAccept_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SAVEOLD
   
   ScreenMode = "Accept"
   iModeOld = iMode
   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SAVEOLD()
On Error GoTo ErrHandle
   
   OldmskDate = mskDate(0).Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GETOLD()
On Error GoTo ErrHandle
   
   mskDate(0).Text = OldmskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GETOLD")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CLEAROLD()
On Error GoTo ErrHandle
   
   OldmskDate = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLEAROLD")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

'Private Sub cmdDate_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   txtDate.Text = GetCalendarDate(txtDate.Text)
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdExcept_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SAVEOLD

   ScreenMode = "Except"
   iModeOld = iMode
   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExcept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
   If mFlagFrom753 Then
      Call frmEMSS753.RefreshData
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function Login() As Boolean
On Error GoTo ErrHandle
    
   Login = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Login")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      mLock.UnlockUI
      frmEMSS715.serviceOption = "T"
      frmEMSS715.TranType = "D"
      frmEMSS715.FlagRecNotO = True
      frmEMSS715.show vbModal, Me
      If Not frmEMSS715.Cancel Then
         
         Call ClearField
         Call Clear_m709
                  
         m709.DOC_NO = Trim$(frmEMSS715.TranNo)
         txtDOC_NO.Text = Trim$(frmEMSS715.TranNo)
         m709.TranType = frmEMSS715.TranType
         m709.FLAG_REC = frmEMSS715.FlagRec
         
         If m709.TranType = "O" Then
            Call GetData_TransPro
         ElseIf m709.TranType = "P" Then
            Call GetData_TransOrg
         End If
         
         
         
         If m709.FLAG_REC = "N" Then
            ScreenMode = "Accept"
''            '04/04/2548
''            mskDate.Text = gConstMskDate
''            '04/04/2548
         ElseIf m709.FLAG_REC = "Y" Then
            ScreenMode = "Except"
         End If
         
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
   
      Else
         iMode = iModeOld
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS715)
   Set frmEMSS715 = Nothing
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

Private Sub cmdView1_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      mLock.UnlockUI
      frmEMSS715.serviceOption = "T"
      frmEMSS715.TranType = "D"
      frmEMSS715.FlagRecNotO = True
      frmEMSS715.show vbModal, Me
      If Not frmEMSS715.Cancel Then
         
         Call ClearField
         Call Clear_m709
                  
         m709.DOC_NO = Trim$(frmEMSS715.TranNo)
         txtDOC_NO.Text = Trim$(frmEMSS715.TranNo)
         m709.TranType = frmEMSS715.TranType
         m709.FLAG_REC = frmEMSS715.FlagRec
         
         
         If m709.TranType = "O" Then
            Call GetData_TransPro
         ElseIf m709.TranType = "P" Then
            Call GetData_TransOrg
         End If
         
         If m709.FLAG_REC = "N" Then
            ScreenMode = "Accept"
         ElseIf m709.FLAG_REC = "Y" Then
            ScreenMode = "Except"
         End If
         
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         
      Else
         iMode = iModeOld
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS715)
   Set frmEMSS715 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.lblScreenName.Caption = FORM_TITLE
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   Call Refresh_Tab_Control(Me)
   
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
   
   Dim i As Integer
   Set mLock = New clsLockUI
   Call mLock.Init(Me)

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAccept.tag = "CONFIRM"
   cmdExcept.tag = "CANCEL"
   cmdSearch.tag = "SEARCH"
   cmdView1.tag = "SEARCH"
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   Call InitForm_Style(Me, True, True)
      
   lost_focus_doc_no = ""
   mSERVICE_OPTION = ""
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   Call InitGrid
   
   cboAuditName.Clone = gCboOfficer
   cboAuditName.LockLevel = cbsOffice
   
   cboAccName.Clone = gCboOfficer
   cboAccName.LockLevel = cbsOffice
   
   cboSenderName.Clone = gCboOfficer
   cboSenderName.LockLevel = cbsOffice
   
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
   
   cboHeadOffName.Clone = gCboOfficer
   cboHeadOffName.LockLevel = cbsOffice
   
   cboStoreName.Clone = gCboOfficer
   cboStoreName.LockLevel = cbsOffice
   
   cboHeadStoreName.Clone = gCboOfficer
   cboHeadStoreName.LockLevel = cbsOffice
   
   SmartTab.AddMenu ("รายละเอียดการตรวจรับอะไหล่")
   SmartTab.AddMenu ("ลงชื่อส่งมอบ")
   SmartTab.AddMenu ("ลงชื่อตรวจรับ")
   SmartTab.ShowMenu
   SmartTab.Selected(0) = True

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   mOld_Doc_no = ""
   mFlagRecNotO = False
   
   If mDocNo <> "" And mTransType <> "" Then
      txtDOC_NO.Text = mDocNo
      If mTransType = "O" Then
         Call GetData_TransPro
      ElseIf mTransType = "P" Then
         Call GetData_TransOrg
      End If
         
      ScreenMode = "Accept"

      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS709 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
      
      
   iMode = iModeOld
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call GETOLD
   
''   mskDate.Text = gConstMskDate
''   txtTRANS_JOURNAL_DATETIME.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim OldScreen As String
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   OldScreen = ScreenMode
   
   If MySaveClick Then
   
      Call CLEAROLD
      
         '03/05/2548
         If m709.TranType = "O" Then
            Call GetData_TransPro
         ElseIf m709.TranType = "P" Then
            Call GetData_TransOrg
         End If
         '03/05/2548
      
      Me.Enabled = True
      iMode = Initial
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
      
      Select Case OldScreen
         Case "Accept"
               cmdAccept.Visible = True
               cmdAccept.Enabled = False
               cmdExcept.Visible = True
               cmdExcept.Enabled = True
         Case "Except"
               cmdAccept.Visible = True
               cmdAccept.Enabled = True
               cmdExcept.Visible = True
               cmdExcept.Enabled = False
      End Select
      
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        Case Initial
            
            cmdAccept.Enabled = False
            cmdExcept.Enabled = False
            
            cmdAccept.Visible = True
            cmdExcept.Visible = True
                        
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            cmdSearch.Visible = True
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdExit.Visible = True
            
            If (Trim$(ScreenMode) <> "") Then
               If ScreenMode = "Accept" Then
                  cmdAccept.Enabled = True
               ElseIf ScreenMode = "Except" Then
                  cmdExcept.Enabled = True
               End If
            
            End If
            
            ScreenMode = ""
            txtDOC_NO.Locked = False
            cmdDate(0).Enabled = False
            mskDate(0).Enabled = False
            
            cboStoreName.Enabled = False
            txtStorePosition.Enabled = False
            mskDate(6).Enabled = False
            cmdDate(6).Enabled = False
            
            cboHeadStoreName.Enabled = False
            txtHeadStorePosition.Enabled = False
            mskDate(7).Enabled = False
            cmdDate(7).Enabled = False
            
            Label2.ForeColor = CONST_TEXT_BLACK
            
        Case Edit
            If ScreenMode = "Accept" Then
               cmdAccept.Enabled = False
               cmdExcept.Enabled = False
               cmdExcept.Visible = False
               cmdDate(0).Enabled = True
               mskDate(0).Enabled = True
               
               Label2.ForeColor = CONST_TEXT_BLUE
            ElseIf ScreenMode = "Except" Then
               cmdExcept.Enabled = False
               cmdAccept.Enabled = False
               cmdAccept.Visible = False
               cmdDate(0).Enabled = False
               mskDate(0).Enabled = False
            End If
            
            txtDOC_NO.Locked = True
            
            
            If ScreenMode = "Accept" Then
               cboStoreName.Enabled = True
               txtStorePosition.Enabled = True
               mskDate(6).Enabled = True
               cmdDate(6).Enabled = True
               
               cboHeadStoreName.Enabled = True
               txtHeadStorePosition.Enabled = True
               mskDate(7).Enabled = True
               cmdDate(7).Enabled = True
            ElseIf ScreenMode = "Except" Then
               cboStoreName.Enabled = False
               txtStorePosition.Enabled = False
               mskDate(6).Enabled = False
               cmdDate(6).Enabled = False
               
               cboHeadStoreName.Enabled = False
               txtHeadStorePosition.Enabled = False
               mskDate(7).Enabled = False
               cmdDate(7).Enabled = False
            End If
               
            
            
        Case Ready
            
            If ScreenMode = "Accept" Then
               cmdAccept.Visible = True
               cmdAccept.Enabled = cBoolTag(cmdAccept.tag)
               cmdExcept.Enabled = False
               cmdExcept.Visible = False
            ElseIf ScreenMode = "Except" Then
               cmdExcept.Visible = True
               cmdExcept.Enabled = cBoolTag(cmdExcept.tag)
               cmdAccept.Enabled = False
               cmdAccept.Visible = False
            End If
                        
            ScreenMode = ""
            txtDOC_NO.Locked = False
            cmdDate(0).Enabled = False
            mskDate(0).Enabled = False
            
            cboStoreName.Enabled = False
            txtStorePosition.Enabled = False
            mskDate(6).Enabled = False
            cmdDate(6).Enabled = False
            
            cboHeadStoreName.Enabled = False
            txtHeadStorePosition.Enabled = False
            mskDate(7).Enabled = False
            cmdDate(7).Enabled = False
            
            Label2.ForeColor = CONST_TEXT_BLACK
            
        Case Else
            

   End Select
   
   cboAuditName.Enabled = False
   txtAuditPosition.Enabled = False
   mskDate(1).Enabled = False
   cmdDate(1).Enabled = False
   
   cboAccName.Enabled = False
   txtAccPosition.Enabled = False
   mskDate(2).Enabled = False
   cmdDate(2).Enabled = False
   
   cboSenderName.Enabled = False
   txtSenderPosition.Enabled = False
   mskDate(3).Enabled = False
   cmdDate(3).Enabled = False
   
   cboApprName.Enabled = False
   txtApprPosition.Enabled = False
   mskDate(4).Enabled = False
   cmdDate(4).Enabled = False
   
   cboHeadOffName.Enabled = False
   txtHeadOffPosition.Enabled = False
   mskDate(5).Enabled = False
   cmdDate(5).Enabled = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next
   
   mSERVICE_OPTION = ""
   Call InitGrid
   lost_focus_doc_no = ""
   mskDate(0).Text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Clear_Field_Except(TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.name <> TEMP_TEXT Then
         obj.Text = ""
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      End If
   Next
   
   mSERVICE_OPTION = ""
   Call InitGrid
   lost_focus_doc_no = ""
   mskDate(0).Text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_Field_Except")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter) 'NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft) 'UNIT_SHORT_NMAE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter) 'MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft) 'PART_CODE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 6, jgexAlignLeft) 'PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 2, jgexAlignRight) 'PRICE
    
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetData_TransPro() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim RowCount As Long
Dim sData As String
Dim sService_option As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim sBUDGET_TYPE As String
Dim sORG_ID As String
Dim sDOC_NO As String
Dim pData() As String
Dim pData2(CONST_COL_COUNT - 1) As String
Dim sTemp As String

   

   GetData_TransPro = False
   
   If m709.DOC_NO = "" Then
      sDOC_NO = Trim$(txtDOC_NO.Text)
   Else
      sDOC_NO = m709.DOC_NO
   End If
   
   sBUDGET_TYPE = gCurrBudgetEquipType
   sORG_ID = gUser.Org_ID
   sService_option = "T" 'frmEMSS709
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
      
   If sDOC_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
      
   
   'CALL SERVICE E7_GetTransPro
   If Not CallService(gSASc, "E7_GetTransPro", pSASD, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
      
   'Check data
   pCode = gSASc.SASDGetValue(lngSout, "RET_CODE")
   pMsg = gSASc.SASDGetValue(lngSout, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(lngSout, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   RowCount = val(sData)
   
   sData = gSASc.SASDGetValue(lngSout, "COL_COUNT")
   ReDim pData(sData) As String
   
  

   'OUTPUT
   Call InitGrid
   
   m709.FLAG_REC = Trim$(gSASc.SASDGetValue(lngSout, "FLAG_REC"))
   If m709.FLAG_REC = "O" Then
      MsgBox "ไม่สามารถดำเนินการได้ เนื่องจากเอกสารมีสถานะจัดทำเอกสาร", vbExclamation, MSG_TITLE_EXCLAMATION
      mFlagRecNotO = True
      GoTo BEFORE_EXIT
   Else
      mFlagRecNotO = False
   End If
   
   m709.trans_id = Trim$(gSASc.SASDGetValue(lngSout, "TRANS_ID"))
   txtDOC_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "DOC_NO"))
   lost_focus_doc_no = Trim$(txtDOC_NO.Text)
   txtDOC_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "DOC_DATE")))
   txtF020_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "F020_NO"))
   txtF020_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "F020_DATE")))
   txtF128_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "F128_NO"))
   txtF128_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "F128_DATE")))
   txtREF_DOC_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "REF_DOC_NO"))
   txtREF_DOC_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "REF_DOC_DATE")))
   '10
   txtINV_DOC_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "INV_DOC_NO"))
   txtINV_DOC_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "INV_DOC_DATE")))
   txtSUPPLIER_NAME.Text = Trim$(gSASc.SASDGetValue(lngSout, "SUPPLIER_NAME"))
   txtREMARK.Text = Trim$(gSASc.SASDGetValue(lngSout, "REMARK"))
   txtCREATE_USER.Text = Trim$(gSASc.SASDGetValue(lngSout, "CREATE_USER"))
   txtCREATE_DATETIME.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME")))
   txtUPDATE_USER.Text = Trim$(gSASc.SASDGetValue(lngSout, "UPDATE_USER"))
   txtUPDATE_DATETIME.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME")))
   txtFROM_ORG_CODE_NAME.Text = Trim$(gSASc.SASDGetValue(lngSout, "FROM_ORG_CODE")) & " " & _
                                Trim$(gSASc.SASDGetValue(lngSout, "FROM_ORG_NAME"))
   txtTO_ORG_CODE_NAME.Text = Trim$(gSASc.SASDGetValue(lngSout, "TO_ORG_CODE")) & " " & _
                              Trim$(gSASc.SASDGetValue(lngSout, "TO_ORG_NAME"))
   '11/04/2548
   'mskDate.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "CONSIGN_DATE")))
   If Trim$(gSASc.SASDGetValue(lngSout, "REC_DATE")) <> "" Then
      mskDate(0).Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "REC_DATE")))
      txtBUDGET_YEAR.Text = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
      txtPAYMENT_PERIOD.Text = SASDGetValue(gSASc, lngSout, "PAYMENT_PERIOD")
   Else
      mskDate(0).Text = gConstMskDate
      txtBUDGET_YEAR.Text = ""
      txtPAYMENT_PERIOD.Text = ""
   End If
   '11/04/2548
   
   '30/03/2548
   'txtTRANS_JOURNAL_DATETIME.Text = ThaiDate(Left$(Trim$(gSASc.SASDGetValue(lngSout, "TRANS_JOURNAL_DATETIME")), 10))
   txtTRANS_JOURNAL_DATETIME.Text = ThaiDate(Left$(Trim$(gSASc.SASDGetValue(lngSout, "REC_JOURNAL_DATETIME")), 10))
   '30/03/2548
   
   cboAuditName.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_NAME")
   txtAuditPosition.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_POS")
   sTemp = SASDGetValue(gSASc, lngSout, "P126_AUDIT_DATE")
   mskDate(1).Text = IIf(sTemp <> "", ThaiDate(sTemp), gConstMskDate)
   
   cboAccName.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_NAME")
   txtAccPosition.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_POS")
   sTemp = SASDGetValue(gSASc, lngSout, "P126_ACC_DATE")
   mskDate(2).Text = IIf(sTemp <> "", ThaiDate(sTemp), gConstMskDate)
   
   cboSenderName.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_NAME")
   txtSenderPosition.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_POS")
   sTemp = SASDGetValue(gSASc, lngSout, "P126_SENDER_DATE")
   mskDate(3).Text = IIf(sTemp <> "", ThaiDate(sTemp), gConstMskDate)
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_NAME")
   txtApprPosition.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_POS")
   sTemp = SASDGetValue(gSASc, lngSout, "P126_APPR_DATE")
   mskDate(4).Text = IIf(sTemp <> "", ThaiDate(sTemp), gConstMskDate)
   
   cboHeadOffName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_NAME")
   txtHeadOffPosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_POS")
   sTemp = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_DATE")
   mskDate(5).Text = IIf(sTemp <> "", ThaiDate(sTemp), gConstMskDate)
   
   cboStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_NAME")
   txtStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_POS")
   sTemp = SASDGetValue(gSASc, lngSout, "P126_STORE_DATE")
   mskDate(6).Text = IIf(sTemp <> "", ThaiDate(sTemp), gConstMskDate)
   
   cboHeadStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_NAME")
   txtHeadStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_POS")
   sTemp = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_DATE")
   mskDate(7).Text = IIf(sTemp <> "", ThaiDate(sTemp), gConstMskDate)
   
   
   'OUTPUT DETAIL
   mCArray.Clear
   For i = 0 To RowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, lngSout, "RECORD", i), "|")
      pData2(CONST_NO) = i + 1
      pData2(CONST_QUANTITY) = pData(C_QUANTITY)
      pData2(CONST_UNIT_SHORT_NAME) = pData(C_UNIT_SHORT_NAME)
      pData2(CONST_MAKE_CODE) = pData(C_MAKE_CODE)
      pData2(CONST_PART_CODE) = pData(C_PART_CODE)
      pData2(CONST_PART_NAME) = pData(C_PART_NAME)
      sTemp = pData(C_PRICE)
      If Trim$(sTemp) <> "" Then
         pData2(CONST_PRICE) = Format_Number(sTemp, 2, True)
      Else
         pData2(CONST_PRICE) = sTemp
      End If
      
      mCArray.Add pData2
      
   Next
   
   mCGridEx.Rebind
      
   GetData_TransPro = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_TransPro")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Function GetData_TransOrg() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim RowCount As Long
Dim sData As String
Dim sService_option As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim sBUDGET_TYPE As String
Dim sORG_ID As String
Dim sDOC_NO As String
Dim pData() As String
Dim pData2(CONST_COL_COUNT - 1) As String
Dim sTemp As String
Dim strTmp As String
   

   GetData_TransOrg = False
   
   If m709.DOC_NO = "" Then
      sDOC_NO = Trim$(txtDOC_NO.Text)
   Else
      sDOC_NO = m709.DOC_NO
   End If
   
   sBUDGET_TYPE = gCurrBudgetEquipType
   sORG_ID = gUser.Org_ID
   sService_option = "T" 'frmEMSS709
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
      
   If sDOC_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TRANS_TYPE", "P") Then GoTo BEFORE_EXIT
      
   
   'CALL SERVICE E7_GetTransOrg
   If Not CallService(gSASc, "E7_GetTransOrg", pSASD, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
      
   
   'Check data
   pCode = gSASc.SASDGetValue(lngSout, "RET_CODE")
   pMsg = gSASc.SASDGetValue(lngSout, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(lngSout, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'            gDetail = pMsg
'            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   RowCount = val(sData)
   
   sData = gSASc.SASDGetValue(lngSout, "COL_COUNT")
   ReDim pData(sData) As String

   ReDim pData(CONST_COL_COUNT - 1) As String

   'OUTPUT
   
   m709.FLAG_REC = Trim$(gSASc.SASDGetValue(lngSout, "FLAG_REC"))
   If m709.FLAG_REC = "O" Then
      MsgBox "ไม่สามารถดำเนินการได้ เนื่องจากเอกสารมีสถานะจัดทำเอกสาร", vbExclamation, MSG_TITLE_EXCLAMATION
      mFlagRecNotO = True
      GoTo BEFORE_EXIT
   Else
      mFlagRecNotO = False
   End If
   
   m709.trans_id = Trim$(gSASc.SASDGetValue(lngSout, "TRANS_ID"))
   txtDOC_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "DOC_NO"))
   lost_focus_doc_no = Trim$(txtDOC_NO.Text)
   txtDOC_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "DOC_DATE")))
   txtREF_DOC_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "REF_DOC_NO"))
   txtREF_DOC_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "REF_DOC_DATE")))
   '10
   txtINV_DOC_NO.Text = Trim$(gSASc.SASDGetValue(lngSout, "INV_DOC_NO"))
   txtINV_DOC_DATE.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "INV_DOC_DATE")))
   txtSUPPLIER_NAME.Text = Trim$(gSASc.SASDGetValue(lngSout, "SUPPLIER_NAME"))
   txtREMARK.Text = Trim$(gSASc.SASDGetValue(lngSout, "REMARK"))
   txtCREATE_USER.Text = Trim$(gSASc.SASDGetValue(lngSout, "CREATE_USER"))
   txtCREATE_DATETIME.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME")))
   txtUPDATE_USER.Text = Trim$(gSASc.SASDGetValue(lngSout, "UPDATE_USER"))
   txtUPDATE_DATETIME.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME")))
   txtFROM_ORG_CODE_NAME.Text = Trim$(gSASc.SASDGetValue(lngSout, "FROM_ORG_CODE")) & " " & _
                                Trim$(gSASc.SASDGetValue(lngSout, "FROM_ORG_NAME"))
   txtTO_ORG_CODE_NAME.Text = Trim$(gSASc.SASDGetValue(lngSout, "TO_ORG_CODE")) & " " & _
                              Trim$(gSASc.SASDGetValue(lngSout, "TO_ORG_NAME"))
   '11/04/2548
   'mskDate.Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "CONSIGN_DATE")))
   If Trim$(gSASc.SASDGetValue(lngSout, "REC_DATE")) <> "" Then
      mskDate(0).Text = ThaiDate(Trim$(gSASc.SASDGetValue(lngSout, "REC_DATE")))
      txtBUDGET_YEAR.Text = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
      txtPAYMENT_PERIOD.Text = SASDGetValue(gSASc, lngSout, "PAYMENT_PERIOD")
   Else
      mskDate(0).Text = gConstMskDate
      txtBUDGET_YEAR.Text = ""
      txtPAYMENT_PERIOD.Text = ""
   End If
   '11/04/2548
   
   
   '30/03/2548
   'txtTRANS_JOURNAL_DATETIME.Text = ThaiDate(Left$(Trim$(gSASc.SASDGetValue(lngSout, "TRANS_JOURNAL_DATETIME")), 10))
   txtTRANS_JOURNAL_DATETIME.Text = ThaiDate(Left$(Trim$(gSASc.SASDGetValue(lngSout, "REC_JOURNAL_DATETIME")), 10))
   '30/03/2548
   
   
   cboAuditName.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_NAME")
   txtAuditPosition.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_AUDIT_DATE")
   mskDate(1).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboAccName.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_NAME")
   txtAccPosition.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_ACC_DATE")
   mskDate(2).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboSenderName.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_NAME")
   txtSenderPosition.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_SENDER_DATE")
   mskDate(3).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_NAME")
   txtApprPosition.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_APPR_DATE")
   mskDate(4).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadOffName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_NAME")
   txtHeadOffPosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_DATE")
   mskDate(5).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_NAME")
   txtStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_STORE_DATE")
   mskDate(6).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_NAME")
   txtHeadStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_DATE")
   mskDate(7).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   
   'OUTPUT DETAIL
   mCArray.Clear
   For i = 0 To RowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, lngSout, "RECORD", i), "|")
      pData2(CONST_NO) = i + 1
      pData2(CONST_QUANTITY) = pData(C_QUANTITY)
      pData2(CONST_UNIT_SHORT_NAME) = pData(C_UNIT_SHORT_NAME)
      pData2(CONST_MAKE_CODE) = pData(C_MAKE_CODE)
      pData2(CONST_PART_CODE) = pData(C_PART_CODE)
      pData2(CONST_PART_NAME) = pData(C_PART_NAME)
      sTemp = pData(C_PRICE)
      If Trim$(sTemp) <> "" Then
         pData2(CONST_PRICE) = Format_Number(sTemp, 2, True)
      Else
         pData2(CONST_PRICE) = sTemp
      End If
      mCArray.Add pData2
      
   Next

   mCGridEx.Rebind
      
      
   GetData_TransOrg = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_TransOrg")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Clear_m709()
On Error GoTo ErrHandle

   m709.trans_id = ""
   mSERVICE_OPTION = ""
   m709.FLAG_REC = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_m709")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle

      MySaveClick = False
      If Not ValidateData Then GoTo BEFORE_EXIT
           
           
      Select Case ScreenMode
         Case "Accept"
            If Not AcceptData Then
               GoTo BEFORE_EXIT
            Else
               cmdAccept.Enabled = False
            End If
         Case "Except"
            If Not ExceptData Then
               GoTo BEFORE_EXIT
            Else
               cmdExcept.Enabled = False
               mskDate(0).Text = gConstMskDate
               txtTRANS_JOURNAL_DATETIME.Text = ""
            End If
      End Select
      
      
      MySaveClick = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

'#################################### AcceptData ##########################################'
Private Function AcceptData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

Dim sTRANS_ID As String
Dim sORG_ID As String
Dim sBUDGET_TYPE As String
Dim sUSER_NAME As String
Dim sService_option As String


   AcceptData = False
   
   sTRANS_ID = Trim$(m709.trans_id)
   sORG_ID = Trim$(gUser.Org_ID)
   sBUDGET_TYPE = Trim$(gCurrBudgetEquipType)
   sUSER_NAME = Trim$(gUser.UserName)
   sService_option = "Y"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(7).Text)) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, "E7_ApproveRecTransfer", lngSin, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   AcceptData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AcceptData")
   Err.Raise gErrhandler.LastErrNo, "AcceptData", gErrhandler.LastErrMsg
End Function

'#################################### ExceptData ##########################################'
Private Function ExceptData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

Dim sTRANS_ID As String
Dim sORG_ID As String
Dim sBUDGET_TYPE As String
Dim sUSER_NAME As String
Dim sService_option As String


   ExceptData = False
   
   sTRANS_ID = Trim$(m709.trans_id)
   sORG_ID = Trim$(gUser.Org_ID)
   sBUDGET_TYPE = Trim$(gCurrBudgetEquipType)
   sUSER_NAME = Trim$(gUser.UserName)
   sService_option = "N"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "REC_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", "") Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", "") Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", "") Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", "") Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", "") Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", "") Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not CallService(gSASc, "E7_ApproveRecTransfer", lngSin, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

   ExceptData = True
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExceptData")
   Err.Raise gErrhandler.LastErrNo, "ExceptData", gErrhandler.LastErrMsg
End Function


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
   
   If Trim$(txtDOC_NO.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDOC_NO.Enabled Then
         txtDOC_NO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If ScreenMode = "Accept" Then
      If Not Validate_Date(mskDate(0).Text, True, , "วันที่รับโอน") Then
         Me.Enabled = True
         If mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      'เจ้าหน้าที่พัสดุ
      If GetLenght(cboStoreName.Text) > 0 Or GetLenght(txtStorePosition.Text) > 0 Then
         If GetLenght(cboStoreName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อเจ้าหน้าที่พัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboStoreName.Enabled Then
               cboStoreName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf GetLenght(txtStorePosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งเจ้าหน้าที่พัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtStorePosition.Enabled Then
               txtStorePosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Not Validate_Date(mskDate(6).Text, False, , "วันที่เจ้าหน้าที่พัสดุ") Then
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If mskDate(6).Enabled Then
            mskDate(6).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mskDate(0).Text <> gConstMskDate And mskDate(6).Text <> gConstMskDate Then
         If DateCompare(mskDate(0), mskDate(6)) < 0 Then
            MsgBox GetMsg(No_Data_Match, "วันที่เจ้าหน้าที่พัสดุ", "วันที่เจ้าหน้าที่พัสดุต้องไม่น้อยกว่าวันที่รับโอน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(2) = True
            If mskDate(6).Enabled And mskDate(6).Visible Then
               mskDate(6).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      'หัวหน้าพัสดุ
      If GetLenght(cboHeadStoreName.Text) > 0 Or GetLenght(txtHeadStorePosition.Text) > 0 Then
         If GetLenght(cboHeadStoreName.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ชื่อหัวหน้าพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If cboHeadStoreName.Enabled Then
               cboHeadStoreName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf GetLenght(txtHeadStorePosition.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, "ตำแหน่งหัวหน้าพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtHeadStorePosition.Enabled Then
               txtHeadStorePosition.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Not Validate_Date(mskDate(7).Text, False, , "วันที่หัวหน้าพัสดุ") Then
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If mskDate(7).Enabled Then
            mskDate(7).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If mskDate(0).Text <> gConstMskDate And mskDate(7).Text <> gConstMskDate Then
         If DateCompare(mskDate(0), mskDate(7)) < 0 Then
            MsgBox GetMsg(No_Data_Match, "วันที่หัวหน้าพัสดุ", "วันที่หัวหน้าพัสดุต้องไม่น้อยกว่าวันที่รับโอน"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            SmartTab.Selected(2) = True
            If mskDate(7).Enabled And mskDate(7).Visible Then
               mskDate(7).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   If Index <> 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(Index).Text, True, , , False, True) Then
      txtPAYMENT_PERIOD.Text = ""
      txtBUDGET_YEAR.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtPAYMENT_PERIOD.Text = GetPeriod(mskDate(Index).Text)
   txtBUDGET_YEAR.Text = GetBudgetYear(mskDate(Index).Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case 0
         fraTab(0).Visible = True
         fraTab(1).Visible = False
         fraTab(2).Visible = False
      Case 1
         fraTab(0).Visible = False
         fraTab(1).Visible = True
         fraTab(2).Visible = False
      Case 2
         fraTab(0).Visible = False
         fraTab(1).Visible = False
         fraTab(2).Visible = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDOC_NO_Change()
On Error GoTo ErrHandle
 
  If Trim$(lost_focus_doc_no) <> "" Then
         lost_focus_doc_no = ""
         If Trim$(txtDOC_NO.Text) <> mOld_Doc_no Then
            mOld_Doc_no = ""
         End If
         Call Clear_Field_Except("txtDOC_NO")
         Call Clear_m709
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_GotFocus()
On Error GoTo ErrHandle
   If txtDOC_NO.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDOC_NO)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDOC_NO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii = 13 And iMode <> Edit Then
         
         If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
            GoTo BEFORE_EXIT
         End If
   
         If Trim$(txtDOC_NO.Text) = "" Then
               iMode = Initial
               Call ClearField
               Call Clear_m709
               mLock.UnlockUI
               If txtDOC_NO.Enabled And txtDOC_NO.Visible Then
                  txtDOC_NO.SetFocus
               End If
               Call SetMode(Me, iMode)
               Call SetButton(iMode)
               GoTo BEFORE_EXIT
         Else
           
            If Trim$(mOld_Doc_no) <> Trim$(txtDOC_NO.Text) Then
                
                mOld_Doc_no = Trim$(txtDOC_NO.Text)
                m709.DOC_NO = Trim$(txtDOC_NO.Text)
                If Not GetData_TransPro Then
                  If mFlagRecNotO Then
                     GoTo BEFORE_EXIT
                  End If
                  
                  If Not GetData_TransOrg Then
                      If mFlagRecNotO Then
                        GoTo BEFORE_EXIT
                     End If
                     
                      Call MsgBox(GetMsg(No_Data_Found, "ใบโอนย้ายเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION)
                   
                      iMode = Initial
                      Call Clear_Field_Except("txtDOC_NO")
                      Call Clear_m709
                      mLock.UnlockUI
                      If txtDOC_NO.Enabled And txtDOC_NO.Visible Then
                         txtDOC_NO.SetFocus
                      End If
                      Call SetMode(Me, iMode)
                      Call SetButton(iMode)
                      
                      mOld_Doc_no = ""
                      
                      GoTo BEFORE_EXIT
                   End If
                End If
                 
                   If m709.FLAG_REC = "N" Then
                      ScreenMode = "Accept"
                   ElseIf m709.FLAG_REC = "Y" Then
                      ScreenMode = "Except"
                   End If
                   
                   iMode = Ready
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   
                End If
                
                mOld_Doc_no = Trim$(txtDOC_NO.Text)
                
           End If
    End If
    


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetPeriod_FromData(pData As String) As String
On Error GoTo ErrHandle
Dim lngTemp As Long
   
'   If gCurrBudgetEquipType = gBudgetType.Gov_Code Then
'         GetPeriod_FromData = pData
'   ElseIf gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
'      If pData >= 0 And pData <= 12 Then
'         GetPeriod_FromData = "12"
'      Else
'         GetPeriod_FromData = "24"
'      End If
'   End If
   
     
   If gCurrBudgetEquipType = gBudgetType.Gov_Code Then
      If Trim$(pData) = "" Then
         If Trim$(txtDOC_DATE.Text) <> "" Then
           GetPeriod_FromData = GetPeriod(txtDOC_DATE.Text)
         Else
           GetPeriod_FromData = ""
         End If
         GoTo BEFORE_EXIT
      End If
      
''      If pData > 12 Then
''         GetPeriod_FromData = "24"
''         GoTo BEFORE_EXIT
''      Else
''         GetPeriod_FromData = "12"
''         GoTo BEFORE_EXIT
''      End If
        '28/12/2004
        GetPeriod_FromData = pData
        '28/12/2004
   ElseIf gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
      If Trim$(pData) = "" Then
         If Trim$(txtDOC_DATE.Text) <> "" Then
           GetPeriod_FromData = GetPeriod(txtDOC_DATE.Text)
         Else
           GetPeriod_FromData = ""
         End If
         GoTo BEFORE_EXIT
      End If
      
''      If pData > 12 Then
''         GetPeriod_FromData = "24"
''         GoTo BEFORE_EXIT
''      Else
''         GetPeriod_FromData = "12"
''         GoTo BEFORE_EXIT
''      End If
        '28/12/2004
        GetPeriod_FromData = pData
        '28/12/2004
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPeriod_FromDate")
   Err.Raise gErrhandler.LastErrNo, "GetPeriod", gErrhandler.LastErrMsg
End Function

Private Function GetPeriod_FromDate(pData As String) As String
On Error GoTo ErrHandle
Dim lngTemp As Long

   If Trim$(pData) = "" Then
      GetPeriod_FromDate = ""
      GoTo BEFORE_EXIT
   End If

   lngTemp = GetPeriod(pData)

   If gCurrBudgetEquipType = gBudgetType.Gov_Code Then
      If lngTemp > 12 Then
         GetPeriod_FromDate = "24"
         GoTo BEFORE_EXIT
      Else
         GetPeriod_FromDate = "12"
         GoTo BEFORE_EXIT
      End If
   ElseIf gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
      If lngTemp > 12 Then
         GetPeriod_FromDate = "24"
         GoTo BEFORE_EXIT
      Else
         GetPeriod_FromDate = "12"
         GoTo BEFORE_EXIT
      End If
   End If
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPeriod_FromDate")
   Err.Raise gErrhandler.LastErrNo, "GetPeriod", gErrhandler.LastErrMsg
End Function

Private Sub cboAuditName_Click()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboAuditName_Change()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboAccName_Click()
   txtAccPosition.Text = cboAccName.Text2
End Sub

Private Sub cboAccName_Change()
   txtAccPosition.Text = cboAccName.Text2
End Sub

Private Sub cboSenderName_Click()
   txtSenderPosition.Text = cboSenderName.Text2
End Sub

Private Sub cboSenderName_Change()
   txtSenderPosition.Text = cboSenderName.Text2
End Sub

Private Sub cboApprName_Click()
   txtApprPosition.Text = cboApprName.Text2
End Sub

Private Sub cboApprName_Change()
   txtApprPosition.Text = cboApprName.Text2
End Sub

Private Sub cboHeadOffName_Click()
   txtHeadOffPosition.Text = cboHeadOffName.Text2
End Sub

Private Sub cboHeadOffName_Change()
   txtHeadOffPosition.Text = cboHeadOffName.Text2
End Sub

Private Sub cboStoreName_Click()
   txtStorePosition.Text = cboStoreName.Text2
End Sub

Private Sub cboStoreName_Change()
   txtStorePosition.Text = cboStoreName.Text2
End Sub

Private Sub cboHeadstoreName_Click()
   txtHeadStorePosition.Text = cboHeadStoreName.Text2
End Sub

Private Sub cboHeadstoreName_Change()
   txtHeadStorePosition.Text = cboHeadStoreName.Text2
End Sub
