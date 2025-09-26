VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS239 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   240
   ClientWidth     =   12045
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7500
   ScaleWidth      =   12045
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExport 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   15
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1470
      TabIndex        =   11
      Top             =   6480
      Width           =   6645
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   13
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   345
         Left            =   6120
         TabIndex        =   12
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   14
         Top             =   180
         Width           =   4845
         _ExtentX        =   8546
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
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2805
         Index           =   0
         Left            =   60
         TabIndex        =   1
         Top             =   150
         Width           =   11580
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   5
            Left            =   8520
            Style           =   1  'Graphical
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   4
            Left            =   6015
            Style           =   1  'Graphical
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.ComboBox cboStepFlag 
            Height          =   315
            Left            =   8955
            Style           =   2  'Dropdown List
            TabIndex        =   60
            Top             =   1995
            Width           =   2010
         End
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   1
            Left            =   9210
            TabIndex        =   58
            Top             =   240
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.ComboBox cboMonth 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   1
            Left            =   7380
            Style           =   2  'Dropdown List
            TabIndex        =   56
            Top             =   240
            Width           =   1485
         End
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   0
            Left            =   6040
            TabIndex        =   54
            Top             =   240
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.ComboBox cboMonth 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   0
            Left            =   4290
            Style           =   2  'Dropdown List
            TabIndex        =   52
            Top             =   240
            Width           =   1485
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   1
            Left            =   7710
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   2340
            Width           =   3225
            _ExtentX        =   5689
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
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   7310
            TabIndex        =   48
            Top             =   2340
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Index           =   1
            Left            =   6600
            TabIndex        =   47
            Top             =   2340
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7710
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   1650
            Width           =   3225
            _ExtentX        =   5689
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   7310
            TabIndex        =   43
            Top             =   1650
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2340
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   1635
            Width           =   3225
            _ExtentX        =   5689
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   1950
            TabIndex        =   40
            Top             =   1635
            Width           =   375
         End
         Begin VB.ComboBox cboOrgTask 
            Height          =   315
            Left            =   6600
            Style           =   2  'Dropdown List
            TabIndex        =   37
            Top             =   1995
            Width           =   1500
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   4060
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   1995
            Width           =   1500
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   8520
            Style           =   1  'Graphical
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   1290
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   6015
            Style           =   1  'Graphical
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   1290
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2040
            TabIndex        =   25
            Top             =   240
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6015
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   945
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8520
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   945
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10110
            TabIndex        =   5
            Top             =   690
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10110
            TabIndex        =   4
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   1950
            TabIndex        =   3
            Top             =   2355
            Width           =   375
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Index           =   0
            Left            =   1260
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   1995
            Width           =   1980
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   0
            Left            =   2340
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   2355
            Width           =   3225
            _ExtentX        =   5689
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
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Index           =   0
            Left            =   1260
            TabIndex        =   7
            Top             =   2355
            Width           =   675
            _ExtentX        =   1191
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
         Begin EMS.SmartTextBox txtInvoiceNo 
            Height          =   315
            Left            =   1260
            TabIndex        =   17
            Top             =   945
            Width           =   2340
            _ExtentX        =   4128
            _ExtentY        =   556
            Alignment       =   2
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7380
            TabIndex        =   19
            Top             =   945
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4875
            TabIndex        =   23
            Top             =   945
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1260
            TabIndex        =   26
            Top             =   1290
            Width           =   2340
            _ExtentX        =   4128
            _ExtentY        =   556
            Alignment       =   2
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   4875
            TabIndex        =   30
            Top             =   1290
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   7380
            TabIndex        =   31
            Top             =   1290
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Index           =   0
            Left            =   1260
            TabIndex        =   39
            Top             =   1635
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Index           =   1
            Left            =   6600
            TabIndex        =   44
            Top             =   1650
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRecBgYear 
            Height          =   315
            Left            =   2920
            TabIndex        =   61
            Top             =   600
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
            Index           =   5
            Left            =   7380
            TabIndex        =   65
            Top             =   600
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   4
            Left            =   4875
            TabIndex        =   66
            Top             =   600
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
         Begin VB.Label lblRecDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เงินเข้าคลัง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3690
            TabIndex        =   68
            Top             =   653
            Width           =   1095
         End
         Begin VB.Label lblRecDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            Height          =   195
            Left            =   6810
            TabIndex        =   67
            Top             =   653
            Width           =   495
         End
         Begin VB.Label lblRecBgYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่เงินเข้ากระทรวงการคลัง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   62
            Top             =   660
            Width           =   2655
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            Height          =   195
            Left            =   8310
            TabIndex        =   59
            Top             =   2055
            Width           =   525
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   8940
            TabIndex        =   57
            Top             =   300
            Width           =   165
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงเดือน"
            Height          =   195
            Left            =   6720
            TabIndex        =   55
            Top             =   300
            Width           =   585
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   5820
            TabIndex        =   53
            Top             =   300
            Width           =   130
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำเดือน"
            Height          =   195
            Left            =   2925
            TabIndex        =   51
            Top             =   300
            Width           =   1275
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทผู้เช่า"
            Height          =   195
            Left            =   75
            TabIndex        =   50
            Top             =   2040
            Width           =   1125
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   6075
            TabIndex        =   46
            Top             =   2400
            Width           =   465
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   5865
            TabIndex        =   42
            Top             =   1710
            Width           =   675
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            Height          =   195
            Left            =   135
            TabIndex        =   38
            Top             =   1710
            Width           =   1065
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทงาน"
            Height          =   195
            Left            =   5685
            TabIndex        =   36
            Top             =   2055
            Width           =   855
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3480
            TabIndex        =   34
            Top             =   2055
            Width           =   465
         End
         Begin VB.Label lblDocDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            Height          =   195
            Left            =   6810
            TabIndex        =   29
            Top             =   1343
            Width           =   495
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3990
            TabIndex        =   28
            Top             =   1343
            Width           =   795
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   27
            Top             =   1350
            Width           =   840
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   210
            TabIndex        =   24
            Top             =   300
            Width           =   1740
         End
         Begin VB.Label lblEndDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            Height          =   195
            Left            =   6810
            TabIndex        =   21
            Top             =   998
            Width           =   495
         End
         Begin VB.Label lblStartDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่แจ้งหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3960
            TabIndex        =   20
            Top             =   998
            Width           =   825
         End
         Begin VB.Label lblInvoice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบแจ้งหนี้เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   135
            TabIndex        =   9
            Top             =   1005
            Width           =   1065
         End
         Begin VB.Label lblRenter 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   840
            TabIndex        =   8
            Top             =   2415
            Width           =   360
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3405
         Left            =   60
         TabIndex        =   10
         Top             =   2985
         Width           =   11580
         _ExtentX        =   20426
         _ExtentY        =   6006
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS239.frx":0000
         FormatStyle(2)  =   "frmACCS239.frx":015C
         FormatStyle(3)  =   "frmACCS239.frx":020C
         FormatStyle(4)  =   "frmACCS239.frx":02C0
         FormatStyle(5)  =   "frmACCS239.frx":0398
         FormatStyle(6)  =   "frmACCS239.frx":0450
         FormatStyle(7)  =   "frmACCS239.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS239.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8190
      Top             =   6570
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS239"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS239"
Private Const SCREEN_ID = "ACCS239"
Private Const TITLE_NAME = "สืบค้นข้อมูลทะเบียนคุมการแจ้งหนี้ค่าเช่าเครื่องจักรกล"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI

Private ColumnName() As String

Private Enum COL
   C_NO
   C_FUND_CODE
   C_RENT_ORG_NAME
   C_RENTER_NAME
   C_SEND_DATE
   C_DOC_TYPE_DATE
   C_DOC_TYPE_NO
   C_DOC_NO
   C_DOC_DATE
   C_W_SEQ_NO
   C_W_AMT
   C_C_SEQ_NO
   C_C_AMT
   C_V_SEQ_NO
   C_V_AMT
   C_O_SEQ_NO
   C_O_AMT
   C_S_SEQ_NO
   C_S_AMT
   C_VAT_AMT
   C_TOTAL_AMT
   C_REMARK
'   C_JR_RCP_BG_YEAR
   C_TREASURY_RCP_DATE
   C_W_PAY_AMT
   C_C_PAY_AMT
   C_V_PAY_AMT
   C_O_PAY_AMT
   C_S_PAY_AMT
   C_TOTAL_PAY_AMT
   C_REMARK_PAY
   C_ORDER_NO
   C_FINE_SEQ_NO
   C_FINE_AMT
   C_COUNT
End Enum

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim i As Integer
   
   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   txtRecBgYear.TabStop = True
   txtRecBgYear.InputStyle = eNumberOnly
   txtRecBgYear.MaxLength = 4
      
   cboStatus.Enabled = True
   cboStatus.TabStop = True
   
   cboRenterType(0).Enabled = True
   cboRenterType(0).TabStop = True
   txtRenterCode(0).Enabled = True
   txtRenterCode(0).TabStop = True
   txtRenterCode(0).alignment = vbCenter
   txtRenterCode(0).InputStyle = eNormal
   txtRenterCode(0).MaxLength = 5
   txtRenterCode(0).MaxValue = 0
   cmdRenter(0).TabStop = True
   txtRenterName(0).Enabled = False
   txtRenterName(0).TabStop = False
   
   
'   cboRenterType(1).Enabled = True
'   cboRenterType(1).TabStop = True
   txtRenterCode(1).Enabled = True
   txtRenterCode(1).TabStop = True
   txtRenterCode(1).alignment = vbCenter
   txtRenterCode(1).InputStyle = eNormal
   txtRenterCode(1).MaxLength = 5
   txtRenterCode(1).MaxValue = 0
   cmdRenter(1).TabStop = True
   txtRenterName(1).Enabled = False
   txtRenterName(1).TabStop = False

   txtInvoiceNo.Enabled = True
   txtInvoiceNo.TabStop = True
   txtInvoiceNo.alignment = vbLeftJustify
   txtInvoiceNo.InputStyle = eNormal
   txtInvoiceNo.MaxLength = 20
   txtInvoiceNo.MaxValue = 0
   
   txtDocNo.Enabled = True
   txtDocNo.TabStop = True
   txtDocNo.alignment = vbLeftJustify
   txtDocNo.InputStyle = eNormal
   txtDocNo.MaxLength = 40
   txtDocNo.MaxValue = 0
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Mask = gConstMskDateFormat
      mskDate(i).Text = gConstMskDate
      mskDate(i).Enabled = True
      mskDate(i).TabStop = True
      cmdDate(i).TabStop = True
   Next i
   
   grdData.TabStop = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   'บรรทัดที่ 1
   txtYear.TabIndex = Index
   Index = Index + 1
   cboMonth(0).TabIndex = Index
   Index = Index + 1
   txtRentYear(0).TabIndex = Index
   Index = Index + 1
   cboMonth(1).TabIndex = Index
   Index = Index + 1
   txtRentYear(1).TabIndex = Index
   Index = Index + 1
   'บรรทัดที่ 2
   txtRecBgYear.TabIndex = Index
   Index = Index + 1
   mskDate(4).TabIndex = Index
   Index = Index + 1
   cmdDate(4).TabIndex = Index
   Index = Index + 1
   mskDate(5).TabIndex = Index
   Index = Index + 1
   cmdDate(5).TabIndex = Index
   Index = Index + 1
   
   'บรรทัดที่ 3
   txtInvoiceNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   'บรรทัดที่ 4
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   'บรรทัดที่ 5
   mskOrg(0).TabIndex = Index
   Index = Index + 1
   cmdOrg(0).TabIndex = Index
   Index = Index + 1
   mskOrg(1).TabIndex = Index
   Index = Index + 1
   cmdOrg(1).TabIndex = Index
   Index = Index + 1
   'บรรทัดที่ 6
   cboRenterType(0).TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cboOrgTask.TabIndex = Index
   Index = Index + 1
   cboStepFlag.TabIndex = Index
   Index = Index + 1
   
   'บรรทัดที่ 7
   txtRenterCode(0).TabIndex = Index
   Index = Index + 1
   cmdRenter(0).TabIndex = Index
   Index = Index + 1
   txtRenterName(0).TabIndex = Index
   Index = Index + 1
   txtRenterCode(1).TabIndex = Index
   Index = Index + 1
   cmdRenter(1).TabIndex = Index
   Index = Index + 1
   txtRenterName(1).TabIndex = Index
   Index = Index + 1
   
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdExport.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtToFile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Integer
   
   Call InitForm_Style(Me, True, True, True)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ค้างชำระ"
   cboStatus.AddItem "ชำระครบแล้ว"
   cboStatus.AddItem "ปิดใบแจ้งหนี้"
   cboStatus.listindex = 0
   
   cboRenterType(0).Clear
   cboRenterType(0).AddItem RENTER_TYPE_DESC_A
   cboRenterType(0).AddItem RENTER_TYPE_DESC_B
   cboRenterType(0).AddItem RENTER_TYPE_DESC_C
   cboRenterType(0).AddItem RENTER_TYPE_DESC_D
   cboRenterType(0).AddItem "ทั้งหมด"
   cboRenterType(0).listindex = 4
   
   cboOrgTask.Clear
   cboOrgTask.AddItem "ทั้งหมด"
   cboOrgTask.AddItem "งานบำรุง"
   cboOrgTask.AddItem "งานก่อสร้าง"
   cboOrgTask.listindex = 0
   
   cboStepFlag.Clear
   cboStepFlag.AddItem "ทั้งหมด"
   cboStepFlag.AddItem "จัดทำเอกสาร"
   cboStepFlag.AddItem "บันทึกเลขที่หนังสือแล้ว"
   cboStatus.listindex = 0
   
   txtYear.Text = gUser.Default_Budget_Year
   
   For i = 0 To cboMonth.count - 1
         cboMonth(i).Clear
         Call LoadComboMonth(cboMonth(i))
         Call cboMonth(i).AddItem("", 0)
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtConditions

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ต้นทุน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯ ผู้ให้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับรายงานจากส่วนบริหารข้อมูลเครื่องจักร", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ออกใบแจ้งหนี้", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบแจ้งหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวด", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่ารหัส W", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวด", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่ารหัส C", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวด", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่ารหัส V", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวด", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่ารหัส O", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวด", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่ารหัส S", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าภาษี", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าเช่า", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงินจากกรมบัญชีกลาง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับเงินรหัส W", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับเงินรหัส C", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับเงินรหัส V", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับเงินรหัส O", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับเงินรหัส S", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมรับเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   ReDim ColumnName(COL.C_COUNT) As String
   ColumnName(COL.C_NO) = "ลำดับที่"
   ColumnName(COL.C_FUND_CODE) = "รหัสศูนย์ต้นทุน"
   ColumnName(COL.C_RENT_ORG_NAME) = "ศูนย์ฯ ผู้ให้เช่า"
   ColumnName(COL.C_RENTER_NAME) = "ผู้เช่า"
   ColumnName(COL.C_SEND_DATE) = "วันที่รับรายงานจากส่วนบริหารข้อมูลเครื่องจักร"
   ColumnName(COL.C_DOC_TYPE_DATE) = "วันที่ออกใบแจ้งหนี้"
   ColumnName(COL.C_DOC_TYPE_NO) = "เลขที่ใบแจ้งหนี้"
   ColumnName(COL.C_DOC_NO) = "เลขที่หนังสือ"
   ColumnName(COL.C_DOC_DATE) = "ลงวันที่"
   ColumnName(COL.C_W_SEQ_NO) = "งวด"
   ColumnName(COL.C_W_AMT) = "ค่าเช่ารหัส W"
   ColumnName(COL.C_C_SEQ_NO) = "งวด"
   ColumnName(COL.C_C_AMT) = "ค่าเช่ารหัส C"
   ColumnName(COL.C_V_SEQ_NO) = "งวด"
   ColumnName(COL.C_V_AMT) = "ค่าเช่ารหัส V"
   ColumnName(COL.C_O_SEQ_NO) = "งวด"
   ColumnName(COL.C_O_AMT) = "ค่าเช่ารหัส O"
   ColumnName(COL.C_S_SEQ_NO) = "งวด"
   ColumnName(COL.C_S_AMT) = "ค่าเช่ารหัส S"
   ColumnName(COL.C_VAT_AMT) = "ค่าภาษี"
   ColumnName(COL.C_TOTAL_AMT) = "รวมค่าเช่า"
   ColumnName(COL.C_REMARK) = "หมายเหตุ"
   ColumnName(COL.C_TREASURY_RCP_DATE) = "วันที่รับเงินจากกรมบัญชีกลาง"
   ColumnName(COL.C_W_PAY_AMT) = "รับเงินรหัส W"
   ColumnName(COL.C_C_PAY_AMT) = "รับเงินรหัส C"
   ColumnName(COL.C_V_PAY_AMT) = "รับเงินรหัส V"
   ColumnName(COL.C_O_PAY_AMT) = "รับเงินรหัส O"
   ColumnName(COL.C_S_PAY_AMT) = "รับเงินรหัส S"
   ColumnName(COL.C_TOTAL_PAY_AMT) = "รวมรับเงิน"
   ColumnName(COL.C_REMARK_PAY) = "หมายเหตุ"
   
   Set fmtCon = grdData.FmtConditions
   With fmtCon
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "1").FormatStyle
               .BackColor = &H80000014
               .FontBold = False
      End With
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "2").FormatStyle
               .BackColor = &HC0FFFF
               .FontBold = True
      End With
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "3").FormatStyle
               .BackColor = &HFFFFC0
               .FontBold = True
      End With
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "4").FormatStyle
               .BackColor = &HC0E0FF
               .FontBold = True
      End With
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   txtYear.Text = gUser.Default_Budget_Year
   cboStatus.listindex = 0
   cboOrgTask.listindex = 0
   cboStepFlag.listindex = 0
   txtInvoiceNo.Text = ""
   txtDocNo.Text = ""
   cboRenterType(0).listindex = 4
   txtRentYear(0).Text = ""
   txtRentYear(1).Text = ""
   txtRecBgYear.Text = ""
   
   For i = 0 To cboMonth.count - 1
      cboMonth(i).listindex = 0
   Next i
      
   For i = 0 To mskDate.count - 1
      mskDate(i).Text = gConstMskDate
   Next i
   
   For i = 0 To 1
      'ศูนย์ผู้ให้เช่า
      mskOrg(i).Text = gConstOrgFormat
      mskOrg(i).tag = ""
      txtOrgName(i).Text = ""
      'ผู้เช่า
      txtRenterCode(i).Text = ""
      txtRenterName(i).Text = ""
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdExport.Enabled = False
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = vbUnchecked
   txtToFile.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   Dim cls As clsRenter
   Dim strMyFr As String
   Dim strMyTo As String
   Dim mm As String
   
   Set cls = New clsRenter
   
   If Not AccValidate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   '====== ค่าเช่าประจำเดือน / ปี
   mm = ""
   strMyFr = ""
   strMyTo = ""
   If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), mm)
      mm = Format$(val(mm), "00")
      If txtRentYear(0).Text = "" Then
            MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRentYear(0).Visible And txtRentYear(0).Enabled Then
               txtRentYear(0).SetFocus
            End If
            GoTo BEFORE_EXIT
      End If
      
      strMyFr = Trim(txtRentYear(0).Text) & mm
   End If
   
   If cboMonth(1).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(1), mm)
      mm = Format$(val(mm), "00")
      If txtRentYear(1).Text = "" Then
            MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRentYear(1).Visible And txtRentYear(1).Enabled Then
               txtRentYear(1).SetFocus
            End If
            GoTo BEFORE_EXIT
      End If
      
      strMyTo = Trim(txtRentYear(1).Text) & mm
   Else
      If cboMonth(0).Text <> "" Then
            cboMonth(1).Text = cboMonth(0).Text
            txtRentYear(1).Text = txtRentYear(0).Text
      End If
      strMyTo = strMyFr
   End If
   
   If val(strMyFr) > val(strMyTo) Then
         MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboMonth(0).Visible And cboMonth(0).Enabled Then
            cboMonth(0).SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
   '==== ปีงบประมาณที่เงินเข้ากระทรวงการคลัง
   If Not AccValidate_Lengh(txtRecBgYear.Text, lblRecBgYear.Caption, 4, 4, False) Then
      mLock.UnlockUI
      If txtRecBgYear.Visible And txtRecBgYear.Enabled Then
         txtRecBgYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   '==== วันที่เงินเข้าคลัง, ถึงวันที่
   If Not AccValidate_Date_FromTo_Ex(mskDate(4), mskDate(5), lblRecDateFr.Caption & "จาก", lblRecDateFr.Caption & "ถึง", False, False, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(4).Visible And mskDate(4).Enabled Then
            mskDate(4).SetFocus
         End If
      Else
         If mskDate(5).Visible And mskDate(5).Enabled Then
            mskDate(5).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   '==== ศูนย์ฯ ผู้ให้เช่า
    If mskOrg(0).Text <> gConstOrgFormat And mskOrg(1).Text = gConstOrgFormat Then mskOrg(1).Text = mskOrg(0).Text
       
    If Not AccValidate_Org_FromTo_Ex(mskOrg(0), txtOrgName(0), mskOrg(1), txtOrgName(1), "ศูนย์ฯ ผู้ให้เช่า", "ศูนย์ฯ ผู้ให้เช่า (ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(0).Visible And mskOrg(0).Enabled Then
                  mskOrg(0).SetFocus
               End If
            Else
               If mskOrg(1).Visible And mskOrg(1).Enabled Then
                  mskOrg(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
    End If
   
   '==== ผู้เช่า =========
   If txtRenterCode(0).Text <> "" And txtRenterCode(1).Text = "" Then
      txtRenterCode(1).Text = txtRenterCode(0).Text
      txtRenterName(1).Text = txtRenterName(0).Text
   End If
   
   If Not AccValidate_Renter_FromTo_ex(cboRenterType(0), txtRenterCode(0), txtRenterCode(1), txtRenterName(0), txtRenterName(1), "ผู้เช่า", "ผู้เช่า (ถึง)", , eERR, False, False) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtRenterCode(0).Visible And txtRenterCode(0).Enabled Then
                  txtRenterCode(0).SetFocus
               End If
            Else
               If txtRenterCode(1).Visible And txtRenterCode(1).Enabled Then
                  txtRenterCode(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
   End If
        
   '===== วันที่แจ้งหนี้
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่แจ้งหนี้จาก", "วันที่แจ้งหนี้ถึง", False, False, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   '===== วันที่หนังสือ
   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่หนังสือจาก", "วันที่หนังสือถึง", False, False, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(2).Visible And mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
      Else
         If mskDate(3).Visible And mskDate(3).Enabled Then
            mskDate(3).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateData = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim seq As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sRENTER_TYPE As String
   Dim sDOC_TYPE_NO As String
   Dim sDOC_TYPE_DATE_FROM As String
   Dim sDOC_TYPE_DATE_TO As String
   Dim sSTATUS As String
   Dim sDOC_DATE_FROM As String
   Dim sDOC_DATE_TO As String
   Dim sDOC_NO As String

   Dim dblW_AMT As Double
   Dim dblC_AMT As Double
   Dim dblV_AMT As Double
   Dim dblO_AMT As Double
   Dim dblS_AMT As Double
   Dim dblVAT_AMT As Double
   Dim dblTOTAL_AMT As Double
   Dim dblW_PAY_AMT As Double
   Dim dblC_PAY_AMT As Double
   Dim dblV_PAY_AMT As Double
   Dim dblO_PAY_AMT As Double
   Dim dblS_PAY_AMT As Double
   Dim dblTOTAL_PAY_AMT As Double
   Dim dblFINE_AMT As Double
   Dim sMonthFr As String
   Dim sMonthTo As String
   Dim sOrgTask As String
   Dim sStepFlag As String
   Dim orderNo As String
   Dim sumStr As String
   Dim tmpData As String
   
   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   
   Select Case cboRenterType(0).listindex
      Case 0
         sRENTER_TYPE = RENTER_TYPE_CODE_A
      Case 1
         sRENTER_TYPE = RENTER_TYPE_CODE_B
      Case 2
         sRENTER_TYPE = RENTER_TYPE_CODE_C
      Case 3
         sRENTER_TYPE = RENTER_TYPE_CODE_D
      Case Else
         sRENTER_TYPE = ""
   End Select
   
   Select Case cboStatus.listindex
      Case 1
         sSTATUS = "Y"
      Case 2
         sSTATUS = "N"
      Case 3
         sSTATUS = "C"
   End Select
   
   Select Case cboOrgTask.listindex
      Case 0: sOrgTask = ""
      Case 1: sOrgTask = "B"   ' งานบำรุง
      Case 2: sOrgTask = "K"   ' งานก่อสร้าง
      Case Else: sOrgTask = ""
   End Select
   
   Select Case cboStepFlag.listindex
      Case 0: sStepFlag = ""
      Case 1: sStepFlag = "M"   ' งานบำรุง
      Case 2: sStepFlag = "A"   ' งานก่อสร้าง
      Case Else: sStepFlag = ""
   End Select
   
   If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), sMonthFr)
      sMonthFr = Format$(val(sMonthFr), "00")
   End If
   
   If cboMonth(1).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(1), sMonthTo)
      sMonthTo = Format$(val(sMonthTo), "00")
   End If
  
   If sMonthFr <> "" And sMonthTo = "" Then sMonthTo = sMonthFr

   sDOC_TYPE_NO = txtInvoiceNo.Text
   sDOC_TYPE_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   sDOC_TYPE_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   sDOC_DATE_FROM = DateDMY2YMD(mskDate(2).Text)
   sDOC_DATE_TO = DateDMY2YMD(mskDate(3).Text)
   sDOC_NO = txtDocNo.Text
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MM_FR", sMonthFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YY_FR", Trim(txtRentYear(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MM_TO", sMonthTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YY_TO", Trim(txtRentYear(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", sOrgTask) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_FLAG", sStepFlag) Then GoTo BEFORE_EXIT
    
   '== ปีงบประมาณที่เงินเข้ากระทรวงการคลัง, วันที่เงินเข้าคลัง, ถึงวันที่
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", Trim(txtRecBgYear.Text)) Then GoTo BEFORE_EXIT
   If mskDate(4).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", DateDMY2YMD(mskDate(4).Text)) Then GoTo BEFORE_EXIT
   End If
   If mskDate(5).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", DateDMY2YMD(mskDate(5).Text)) Then GoTo BEFORE_EXIT
   End If
   
   '== ศูนย์ฯ ผู้ให้เช่า
   If mskOrg(0).Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", Unformat_Org(mskOrg(0).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", Unformat_Org(mskOrg(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   '== ผู้เช่า
   If sRENTER_TYPE <> "" Then If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRENTER_TYPE) Then GoTo BEFORE_EXIT
   If txtRenterCode(0).Text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", Trim(txtRenterCode(0).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", Trim(txtRenterCode(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_TYPE_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE_NO", sDOC_TYPE_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_TYPE_DATE_FROM <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE_DATE_FROM", sDOC_TYPE_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_TYPE_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE_DATE_TO", sDOC_TYPE_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sSTATUS <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_DATE_FROM <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", sDOC_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDOC_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A2_SrhRentQuote", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_FUND_CODE, "FUND_CODE")
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL.C_DOC_TYPE_DATE, "DOC_TYPE_DATE")
   Call cls.SetValue(COL.C_DOC_TYPE_NO, "DOC_TYPE_NO")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_W_SEQ_NO, "W_SEQ_NO")
   Call cls.SetValue(COL.C_W_AMT, "W_AMT")
   Call cls.SetValue(COL.C_C_SEQ_NO, "C_SEQ_NO")
   Call cls.SetValue(COL.C_C_AMT, "C_AMT")
   Call cls.SetValue(COL.C_V_SEQ_NO, "V_SEQ_NO")
   Call cls.SetValue(COL.C_V_AMT, "V_AMT")
   Call cls.SetValue(COL.C_O_SEQ_NO, "O_SEQ_NO")
   Call cls.SetValue(COL.C_O_AMT, "O_AMT")
   Call cls.SetValue(COL.C_S_SEQ_NO, "S_SEQ_NO")
   Call cls.SetValue(COL.C_S_AMT, "S_AMT")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
'   Call cls.SetValue(COL.C_JR_RCP_BG_YEAR, "JR_RCP_BG_YEAR")
   Call cls.SetValue(COL.C_TREASURY_RCP_DATE, "TREASURY_RCP_DATE")
   Call cls.SetValue(COL.C_W_PAY_AMT, "W_PAY_AMT")
   Call cls.SetValue(COL.C_C_PAY_AMT, "C_PAY_AMT")
   Call cls.SetValue(COL.C_V_PAY_AMT, "V_PAY_AMT")
   Call cls.SetValue(COL.C_O_PAY_AMT, "O_PAY_AMT")
   Call cls.SetValue(COL.C_S_PAY_AMT, "S_PAY_AMT")
   Call cls.SetValue(COL.C_TOTAL_PAY_AMT, "TOTAL_PAY_AMT")
   Call cls.SetValue(COL.C_REMARK_PAY, "REMARK_PAY")
   Call cls.SetValue(COL.C_FINE_SEQ_NO, "FINE_SEQ_NO")
   Call cls.SetValue(COL.C_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COL.C_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")
   
   seq = 0
   For i = 0 To RowCount - 1
      
      sumStr = ""
      orderNo = ""
      orderNo = cls.GetValue(COL.C_ORDER_NO)
      
      pData(COL.C_FUND_CODE) = cls.GetValue(COL.C_FUND_CODE)
      pData(COL.C_SEND_DATE) = ThaiDate(cls.GetValue(COL.C_SEND_DATE))
      pData(COL.C_DOC_TYPE_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_TYPE_DATE))
      pData(COL.C_DOC_TYPE_NO) = cls.GetValue(COL.C_DOC_TYPE_NO)
      
      If orderNo = "3" Then
            sumStr = "ผลรวมของวันที่ " & ThaiDate(cls.GetValue(COL.C_DOC_DATE))
            tmpData = cls.GetValue(COL.C_DOC_NO)
            pData(COL.C_NO) = ""
            pData(COL.C_RENT_ORG_NAME) = sumStr
            pData(COL.C_DOC_NO) = ""
            pData(COL.C_DOC_DATE) = ""
      ElseIf orderNo = "2" Then
            sumStr = "รวม " & cls.GetValue(COL.C_DOC_NO)
            tmpData = cls.GetValue(COL.C_DOC_DATE)
            pData(COL.C_NO) = ""
            pData(COL.C_RENT_ORG_NAME) = sumStr
            pData(COL.C_DOC_NO) = ""
            pData(COL.C_DOC_DATE) = ""
      Else
            seq = seq + 1
            pData(COL.C_NO) = seq
            pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
            pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
            pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      End If
      
      pData(COL.C_W_SEQ_NO) = cls.GetValue(COL.C_W_SEQ_NO)
      pData(COL.C_W_AMT) = Format_Money(cls.GetValue(COL.C_W_AMT))
      pData(COL.C_C_SEQ_NO) = cls.GetValue(COL.C_C_SEQ_NO)
      pData(COL.C_C_AMT) = Format_Money(cls.GetValue(COL.C_C_AMT))
      pData(COL.C_V_SEQ_NO) = cls.GetValue(COL.C_V_SEQ_NO)
      pData(COL.C_V_AMT) = Format_Money(cls.GetValue(COL.C_V_AMT))
      pData(COL.C_O_SEQ_NO) = cls.GetValue(COL.C_O_SEQ_NO)
      pData(COL.C_O_AMT) = Format_Money(cls.GetValue(COL.C_O_AMT))
      pData(COL.C_S_SEQ_NO) = cls.GetValue(COL.C_S_SEQ_NO)
      pData(COL.C_S_AMT) = Format_Money(cls.GetValue(COL.C_S_AMT))
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
'      pData(COL.C_JR_RCP_BG_YEAR) = cls.GetValue(COL.C_JR_RCP_BG_YEAR)
      pData(COL.C_TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_TREASURY_RCP_DATE))
      pData(COL.C_W_PAY_AMT) = Format_Money(cls.GetValue(COL.C_W_PAY_AMT))
      pData(COL.C_C_PAY_AMT) = Format_Money(cls.GetValue(COL.C_C_PAY_AMT))
      pData(COL.C_V_PAY_AMT) = Format_Money(cls.GetValue(COL.C_V_PAY_AMT))
      pData(COL.C_O_PAY_AMT) = Format_Money(cls.GetValue(COL.C_O_PAY_AMT))
      pData(COL.C_S_PAY_AMT) = Format_Money(cls.GetValue(COL.C_S_PAY_AMT))
      pData(COL.C_TOTAL_PAY_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_PAY_AMT))
      pData(COL.C_REMARK_PAY) = cls.GetValue(COL.C_REMARK_PAY)
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_FINE_SEQ_NO) = cls.GetValue(COL.C_FINE_SEQ_NO)
      pData(COL.C_FINE_AMT) = Format_Money(cls.GetValue(COL.C_FINE_AMT))
      pData(COL.C_VAT_AMT) = Format_Money(cls.GetValue(COL.C_VAT_AMT))
      pData(COL.C_ORDER_NO) = orderNo
      
      dblW_AMT = dblW_AMT + CDbl(Unformat_Money(pData(COL.C_W_AMT)))
      dblC_AMT = dblC_AMT + CDbl(Unformat_Money(pData(COL.C_C_AMT)))
      dblV_AMT = dblV_AMT + CDbl(Unformat_Money(pData(COL.C_V_AMT)))
      dblO_AMT = dblO_AMT + CDbl(Unformat_Money(pData(COL.C_O_AMT)))
      dblS_AMT = dblS_AMT + CDbl(Unformat_Money(pData(COL.C_S_AMT)))
      dblVAT_AMT = dblVAT_AMT + CDbl(Unformat_Money(pData(COL.C_VAT_AMT)))
      dblTOTAL_AMT = dblTOTAL_AMT + CDbl(Unformat_Money(pData(COL.C_TOTAL_AMT)))
      dblW_PAY_AMT = dblW_PAY_AMT + CDbl(Unformat_Money(pData(COL.C_W_PAY_AMT)))
      dblC_PAY_AMT = dblC_PAY_AMT + CDbl(Unformat_Money(pData(COL.C_C_PAY_AMT)))
      dblV_PAY_AMT = dblV_PAY_AMT + CDbl(Unformat_Money(pData(COL.C_V_PAY_AMT)))
      dblO_PAY_AMT = dblO_PAY_AMT + CDbl(Unformat_Money(pData(COL.C_O_PAY_AMT)))
      dblS_PAY_AMT = dblS_PAY_AMT + CDbl(Unformat_Money(pData(COL.C_S_PAY_AMT)))
      dblTOTAL_PAY_AMT = dblTOTAL_PAY_AMT + CDbl(Unformat_Money(pData(COL.C_TOTAL_PAY_AMT)))
      dblFINE_AMT = dblFINE_AMT + CDbl(Unformat_Money(pData(COL.C_FINE_AMT)))
      
  
      pData(COL.C_FINE_SEQ_NO) = ""
      pData(COL.C_FINE_AMT) = ""
 
      mCArray.Add pData
   Next i
   
      pData(COL.C_NO) = ""
      pData(COL.C_FUND_CODE) = ""
      pData(COL.C_RENT_ORG_NAME) = "รวมทั้งสิ้น"
      pData(COL.C_SEND_DATE) = ""
      pData(COL.C_DOC_TYPE_DATE) = ""
      pData(COL.C_DOC_TYPE_NO) = ""
      pData(COL.C_DOC_NO) = ""
      pData(COL.C_DOC_DATE) = ""
      pData(COL.C_W_SEQ_NO) = ""
      pData(COL.C_W_AMT) = Format_Money(str(dblW_AMT))
      pData(COL.C_C_SEQ_NO) = ""
      pData(COL.C_C_AMT) = Format_Money(str(dblC_AMT))
      pData(COL.C_V_SEQ_NO) = ""
      pData(COL.C_V_AMT) = Format_Money(str(dblV_AMT))
      pData(COL.C_O_SEQ_NO) = ""
      pData(COL.C_O_AMT) = Format_Money(str(dblO_AMT))
      pData(COL.C_S_SEQ_NO) = ""
      pData(COL.C_S_AMT) = Format_Money(str(dblS_AMT))
      pData(COL.C_TOTAL_AMT) = Format_Money(str(dblTOTAL_AMT))
      pData(COL.C_REMARK) = ""
'      pData(COL.C_JR_RCP_BG_YEAR) = ""
      pData(COL.C_ORDER_NO) = "4"
      pData(COL.C_TREASURY_RCP_DATE) = ""
      pData(COL.C_W_PAY_AMT) = Format_Money(str(dblW_PAY_AMT))
      pData(COL.C_C_PAY_AMT) = Format_Money(str(dblC_PAY_AMT))
      pData(COL.C_V_PAY_AMT) = Format_Money(str(dblV_PAY_AMT))
      pData(COL.C_O_PAY_AMT) = Format_Money(str(dblO_PAY_AMT))
      pData(COL.C_S_PAY_AMT) = Format_Money(str(dblS_PAY_AMT))
      pData(COL.C_TOTAL_PAY_AMT) = Format_Money(str(dblTOTAL_PAY_AMT))
      pData(COL.C_REMARK_PAY) = ""
      pData(COL.C_FINE_SEQ_NO) = ""
      pData(COL.C_FINE_AMT) = Format_Money(str(dblFINE_AMT))
      pData(COL.C_VAT_AMT) = Format_Money(str(dblFINE_AMT))
      pData(COL.C_RENTER_NAME) = ""
      pData(COL.C_FINE_SEQ_NO) = ""
      pData(COL.C_FINE_AMT) = ""
      
      mCArray.Add pData

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboMonth_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOrgTask_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOrgTask_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
   If cboRenterType(Index).listindex = 4 Then
      txtRenterCode(0).Text = ""
      txtRenterCode(0).tag = ""
      txtRenterCode(0).Locked = True
      cmdRenter(0).Enabled = False
      
      txtRenterCode(1).Text = ""
      txtRenterCode(1).tag = ""
      txtRenterCode(1).Locked = True
      cmdRenter(1).Enabled = False
   Else
      txtRenterCode(0).Locked = False
      cmdRenter(0).Enabled = True
      txtRenterCode(1).Locked = False
      cmdRenter(1).Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStepFlag_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStepFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
      cmdExport.Enabled = True
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      cmdExport.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
   grdData.TabStop = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim FileName As String
   
   If chkToFile.value Then
      FileName = Trim$(txtToFile.Text)

      If Not ExportFile.ExportFile(FileName, ColumnName, mCArray) Then GoTo BEFORE_EXIT
      MsgBox "นำลงไฟล์เรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not OnCmdOrgClick(mskOrg(Index), txtOrgName(Index)) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click(Index As Integer)
On Error GoTo ErrHandle

   Dim cls As clsRenter
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsRenter
   
   If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboRenterType(Index), cls) Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not LoadData Then
      Call ClearGrid
      grdData.TabStop = False
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   grdData.TabStop = True
   
   mLock.UnlockUI
   chkToFile.Enabled = True
  If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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

'==================================== Button ====================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   mskOrg(Index).tag = ""
   txtOrgName(Index).Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, mskOrg(Index)) Then GoTo BEFORE_EXIT
   
   mskOrg(Index).Text = cls.org_fullcode
   mskOrg(Index).tag = cls.ORG_ID
   txtOrgName(Index).Text = cls.org_name
      
BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskOrg(Index).Visible And mskOrg(Index).Enabled Then
      mskOrg(Index).SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvoiceNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvoiceNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtInvoiceNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtInvoiceNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvoiceNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRecBgYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecBgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRecBgYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRecBgYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecBgYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtRenterCode(Index).tag = ""
   txtRenterName(Index).Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Set cls = New clsRenter

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If txtRenterCode(Index).Text = "" Then GoTo BEFORE_EXIT

   If Not AccGetRenter(cboRenterType(0), txtRenterCode(Index), txtRenterName(Index), cls) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Set cls = Nothing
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

Private Sub txtRentYear_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToFile_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtToFile)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToFile_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
