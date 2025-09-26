VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS256 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7515
   ClientLeft      =   0
   ClientTop       =   -105
   ClientWidth     =   12375
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7515
   ScaleWidth      =   12375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   0
      TabIndex        =   6
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2745
         Index           =   0
         Left            =   90
         TabIndex        =   7
         Top             =   150
         Width           =   11535
         Begin VB.ComboBox cboOrgTask 
            Height          =   315
            Left            =   7950
            Style           =   2  'Dropdown List
            TabIndex        =   55
            Top             =   1630
            Width           =   1500
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   1
            Left            =   2310
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   2325
            Width           =   3400
            _ExtentX        =   6006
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
            Left            =   1905
            TabIndex        =   52
            Top             =   2330
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Index           =   1
            Left            =   1260
            TabIndex        =   51
            Top             =   2330
            Width           =   645
            _ExtentX        =   1138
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
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Index           =   1
            Left            =   2310
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   1295
            Width           =   3400
            _ExtentX        =   6006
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
         Begin VB.CommandButton cmdRentOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   1905
            TabIndex        =   46
            Top             =   1295
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   1
            Left            =   9705
            TabIndex        =   44
            Top             =   2325
            Width           =   585
            _ExtentX        =   1032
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
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   0
            Left            =   9705
            TabIndex        =   43
            Top             =   1965
            Width           =   585
            _ExtentX        =   1032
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
            Left            =   7950
            Style           =   2  'Dropdown List
            TabIndex        =   38
            Top             =   1965
            Width           =   1485
         End
         Begin VB.ComboBox cboMonth 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   1
            Left            =   7950
            Style           =   2  'Dropdown List
            TabIndex        =   37
            Top             =   2325
            Width           =   1485
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Index           =   0
            Left            =   1260
            TabIndex        =   36
            Top             =   1965
            Width           =   645
            _ExtentX        =   1138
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
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   1905
            TabIndex        =   33
            Top             =   1965
            Width           =   375
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   1260
            Style           =   2  'Dropdown List
            TabIndex        =   32
            Top             =   1630
            Width           =   2025
         End
         Begin VB.CommandButton cmdRentOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   1905
            TabIndex        =   28
            Top             =   950
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1960
            TabIndex        =   24
            Top             =   240
            Width           =   585
            _ExtentX        =   1032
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   1905
            TabIndex        =   12
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10170
            TabIndex        =   11
            Top             =   240
            Width           =   1200
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10170
            TabIndex        =   10
            Top             =   660
            Width           =   1200
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   9060
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1295
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   9060
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   950
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCloseDocNo 
            Height          =   315
            Left            =   7950
            TabIndex        =   13
            Top             =   240
            Width           =   2000
            _ExtentX        =   3519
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7950
            TabIndex        =   14
            Top             =   1295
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
            Left            =   7950
            TabIndex        =   15
            Top             =   950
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2310
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   600
            Width           =   3400
            _ExtentX        =   6006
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1260
            TabIndex        =   23
            Top             =   600
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   25
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtRefDocNo 
            Height          =   315
            Left            =   7950
            TabIndex        =   26
            Top             =   600
            Width           =   2000
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Index           =   0
            Left            =   2310
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   950
            Width           =   3400
            _ExtentX        =   6006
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
         Begin MSMask.MaskEdBox mskRentOrg 
            Height          =   315
            Index           =   0
            Left            =   1260
            TabIndex        =   30
            Top             =   950
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   0
            Left            =   2310
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   1965
            Width           =   3400
            _ExtentX        =   6006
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
         Begin MSMask.MaskEdBox mskRentOrg 
            Height          =   315
            Index           =   1
            Left            =   1260
            TabIndex        =   47
            Top             =   1295
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทงาน"
            Height          =   195
            Left            =   6570
            TabIndex        =   54
            Top             =   1695
            Width           =   1305
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   825
            TabIndex        =   50
            Top             =   2390
            Width           =   345
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทผู้เช่า"
            Height          =   195
            Left            =   105
            TabIndex        =   49
            Top             =   1690
            Width           =   1065
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   825
            TabIndex        =   45
            Top             =   1355
            Width           =   345
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   9480
            TabIndex        =   42
            Top             =   2385
            Width           =   165
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   9510
            TabIndex        =   41
            Top             =   2025
            Width           =   135
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   7560
            TabIndex        =   40
            Top             =   2385
            Width           =   315
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำเดือน"
            Height          =   195
            Left            =   6600
            TabIndex        =   39
            Top             =   2025
            Width           =   1275
         End
         Begin VB.Label lblRenter 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   34
            Top             =   2025
            Width           =   360
         End
         Begin VB.Label lblRentOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   135
            TabIndex        =   31
            Top             =   1010
            Width           =   1035
         End
         Begin VB.Label lblRefDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงใบแจ้งหนี้/เพิ่มหนี้เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5805
            TabIndex        =   27
            Top             =   660
            Width           =   2070
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   22
            Top             =   300
            Width           =   1740
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ออกใบแจ้งหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   75
            TabIndex        =   20
            Top             =   660
            Width           =   1095
         End
         Begin VB.Label lblCloseDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสืออ้างอิงการปิด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6150
            TabIndex        =   19
            Top             =   300
            Width           =   1725
         End
         Begin VB.Label lblStartDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสืออ้างอิงการปิด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6195
            TabIndex        =   18
            Top             =   1003
            Width           =   1680
         End
         Begin VB.Label lblEndDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   7695
            TabIndex        =   17
            Top             =   1348
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3525
         Left            =   90
         TabIndex        =   21
         Top             =   2910
         Width           =   11520
         _ExtentX        =   20320
         _ExtentY        =   6218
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
         FormatStyle(1)  =   "frmACCS256.frx":0000
         FormatStyle(2)  =   "frmACCS256.frx":015C
         FormatStyle(3)  =   "frmACCS256.frx":020C
         FormatStyle(4)  =   "frmACCS256.frx":02C0
         FormatStyle(5)  =   "frmACCS256.frx":0398
         FormatStyle(6)  =   "frmACCS256.frx":0450
         FormatStyle(7)  =   "frmACCS256.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS256.frx":0550
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   5
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   4
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1410
      TabIndex        =   0
      Top             =   6480
      Width           =   6345
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5850
         TabIndex        =   1
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   3
         Top             =   180
         Width           =   4575
         _ExtentX        =   8070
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
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7800
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS256"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS256"
Private Const SCREEN_ID = "ACCS256"
Private Const TITLE_NAME = "สืบค้นข้อมูลการปิดใบแจ้งหนี้ค่าเช่า"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_Rev As CgrdArray
Private mLock As ClsLockUI
Private clsRpt As clsPrintGrid

Private mErrCode As Long

Private Enum COL
   C_CLOSE_DOC_NO
   C_CLOSE_DOC_DATE
   C_RENT_ORG_NAME
   C_RENTER_NAME
   C_REF_INV_DOC_NO
   C_REF_DOC_NO
   C_REF_DOC_DATE
   C_REASON_CLOSE
   C_TOT_INV_AMT
   C_REMAIN_W_AMT
   C_REMAIN_C_AMT
   C_REMAIN_V_AMT
   C_REMAIN_O_AMT
   C_REMAIN_S_AMT
   C_REMAIN_VAT_AMT
   C_TOTAL_REMAIN
   C_TOT_RCP_AMT
   C_TOT_SEND_AMT
   C_TOTAL_FLAG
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
   
   For i = 0 To txtRenterCode.count - 1
      txtRenterCode(i).Enabled = True
      txtRenterCode(i).TabStop = True
      txtRenterCode(i).alignment = vbCenter
      txtRenterCode(i).InputStyle = eNormal
      txtRenterCode(i).MaxLength = 5
      txtRenterCode(i).MaxValue = 0
   Next i
   
   txtCloseDocNo.Enabled = True
   txtCloseDocNo.TabStop = True
   txtCloseDocNo.alignment = vbLeftJustify
   txtCloseDocNo.InputStyle = eNormal
   txtCloseDocNo.MaxLength = 40
   txtCloseDocNo.MaxValue = 0
   
   txtRefDocNo.Enabled = True
   txtRefDocNo.TabStop = True
   txtRefDocNo.alignment = vbLeftJustify
   txtRefDocNo.InputStyle = eNormal
   txtRefDocNo.MaxLength = 20
   txtRefDocNo.MaxValue = 0
   
   mskOrg.Enabled = True
   mskOrg.TabStop = True
   mskOrg.Mask = gConstOrg
   
   cmdOrg.TabStop = True
   
   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   txtOrgName.alignment = vbLeftJustify
      
   For i = 0 To mskRentOrg.count - 1
      mskRentOrg(i).Enabled = True
      mskRentOrg(i).TabStop = True
      mskRentOrg(i).Mask = gConstOrg

      cmdRentOrg(i).TabStop = True

      txtRentOrgName(i).Enabled = False
      txtRentOrgName(i).TabStop = False
      txtRentOrgName(i).alignment = vbLeftJustify
   Next i
   
   mskDate(0).Mask = gConstMskDateFormat
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(0).TabStop = True
   
   mskDate(1).Mask = gConstMskDateFormat
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).TabStop = True
   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   grdData.TabStop = False
   chkToFile.TabStop = True
   txtToFile.TabStop = True
   cmdToFile.TabStop = True
   cmdExit.TabStop = True
      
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
   txtYear.tabIndex = Index
   Index = Index + 1
   txtCloseDocNo.tabIndex = Index
   Index = Index + 1
   txtRefDocNo.tabIndex = Index
   Index = Index + 1
   mskOrg.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtOrgName.tabIndex = Index
   Index = Index + 1
   mskRentOrg(0).tabIndex = Index
   Index = Index + 1
   cmdRentOrg(0).tabIndex = Index
   Index = Index + 1
   txtRentOrgName(0).tabIndex = Index
   Index = Index + 1
   mskRentOrg(1).tabIndex = Index
   Index = Index + 1
   cmdRentOrg(1).tabIndex = Index
   Index = Index + 1
   txtRentOrgName(1).tabIndex = Index
   Index = Index + 1
   cboRenterType.tabIndex = Index
   Index = Index + 1
   txtRenterCode(0).tabIndex = Index
   Index = Index + 1
   cmdRenter(0).tabIndex = Index
   Index = Index + 1
   txtRenterName(0).tabIndex = Index
   Index = Index + 1
   txtRenterCode(1).tabIndex = Index
   Index = Index + 1
   cmdRenter(1).tabIndex = Index
   Index = Index + 1
   txtRenterName(1).tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   cboOrgTask.tabIndex = Index
   Index = Index + 1
   cboMonth(0).tabIndex = Index
   Index = Index + 1
   txtRentYear(0).tabIndex = Index
   Index = Index + 1
   cboMonth(1).tabIndex = Index
   Index = Index + 1
   txtRentYear(1).tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   txtToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
Dim i As Integer

   Call InitForm_Style(Me, True, True, True)
      
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.AddItem "ทั้งหมด"
   cboRenterType.listindex = 4
   
   txtYear.Text = gUser.Default_Budget_Year
   
   For i = 0 To cboMonth.count - 1
         cboMonth(i).Clear
         Call LoadComboMonth(cboMonth(i))
         Call cboMonth(i).AddItem("", 0)
   Next i
     
   cboOrgTask.Clear
   cboOrgTask.AddItem "ทั้งหมด"
   cboOrgTask.AddItem "งานบำรุง"
   cboOrgTask.AddItem "งานก่อสร้าง"
   cboOrgTask.listindex = 0
   
   SendKeys "{TAB}"
      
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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Set clsRpt = New clsPrintGrid

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสืออ้างอิงการปิด", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสืออ้างอิงการปิด", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯ ผู้ให้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบแจ้งหนี้ / เพิ่มหนี้เลขที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลในการปิด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระรหัส W", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระรหัส C", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระรหัส V", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระรหัส O", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระรหัส S", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินภาษีมูลค่าเพิ่มที่ค้างชำระ", 4, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระทั้งสิ้น", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระทั้งสิ้น", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับเงินจากกรมบัญชีกลาง", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TOTAL_FLAG", 3, jgexAlignLeft, , , False)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   'O = org total
   'A = all total
   Dim fmtCon As JSFmtConditions
   Set fmtCon = grdData.FmtConditions
   With fmtCon
      With .Add(COL.C_TOTAL_FLAG + 1, jgexEqual, "O").FormatStyle
         .BackColor = &HC0FFFF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
      With .Add(COL.C_TOTAL_FLAG + 1, jgexEqual, "A").FormatStyle
         .BackColor = &HC0E0FF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
   End With

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   Dim i As Integer
   'ปีงบประมาณ
   txtYear.Text = gUser.Default_Budget_Year
   '  เลขที่หนังสืออ้างอิงการปิด
   txtCloseDocNo.Text = ""
'   อ้างอิงใบแจ้งหนี้/เพิ่มหนี้เลขที่
   txtRefDocNo.Text = ""
'   ผู้ออกใบแจ้งหนี้
   mskOrg.Text = gConstOrgFormat
   mskOrg.tag = ""
   txtOrgName.Text = ""
'   ศูนย์ฯ ผู้ให้เช่า
    For i = 0 To mskRentOrg.count - 1
         mskRentOrg(i).Text = gConstOrgFormat
         mskRentOrg(i).tag = ""
         txtRentOrgName(i).Text = ""
    Next i
'   ประเภทผู้เช่า
   cboRenterType.listindex = 4
'   ผู้เช่า
    For i = 0 To txtRenterCode.count - 1
         txtRenterCode(i).Text = ""
         txtRenterCode(i).tag = ""
         txtRenterName(i).Text = ""
    Next i
'    วันที่หนังสืออ้างอิงการปิด
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
'   ประเภทงาน
   cboOrgTask.listindex = 0
'   ค่าเช่าประจำเดือน
   For i = 0 To cboMonth.count - 1
      cboMonth(i).listindex = 0
      txtRentYear(i).Text = ""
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
      mCGridEx.Rebind
   End If
   
   cmdPrint.Enabled = False
   chkToFile.value = Unchecked
   txtToFile.Text = ""
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim strMyFr As String
   Dim strMyTo As String
   Dim mm As String
   Dim eERR As Enum_ErrorType
   
   'ปีงบประมาณ
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
'   เลขที่หนังสืออ้างอิงการปิด
   If Not AccValidate_Lengh(txtCloseDocNo.Text, lblCloseDocNo.Caption, 1, 40, , False) Then
      mLock.UnlockUI
      If txtCloseDocNo.Visible And txtCloseDocNo.Enabled Then
         txtCloseDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
'   อ้างอิงใบแจ้งหนี้/เพิ่มหนี้เลขที่
   If Not AccValidate_Lengh(txtRefDocNo.Text, lblRefDocNo.Caption, 1, 20, , False) Then
      mLock.UnlockUI
      If txtRefDocNo.Visible And txtRefDocNo.Enabled Then
         txtRefDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
'   ผู้ออกใบแจ้งหนี้
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
'   ศูนย์ฯ ผู้ให้เช่า
   If mskRentOrg(0).Text <> gConstOrgFormat And mskRentOrg(1).Text = gConstOrgFormat Then mskRentOrg(1).Text = mskRentOrg(0).Text
   If txtRentOrgName(0).Text <> "" And txtRentOrgName(1).Text = "" Then txtRentOrgName(1).Text = txtRentOrgName(0).Text
       
   If Not AccValidate_Org_FromTo_Ex(mskRentOrg(0), txtRentOrgName(0), mskRentOrg(1), txtRentOrgName(1), "ศูนย์ฯ ผู้ให้เช่า", "ศูนย์ฯ ผู้ให้เช่า (ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskRentOrg(0).Visible And mskRentOrg(0).Enabled Then
                  mskRentOrg(0).SetFocus
               End If
            Else
               If mskRentOrg(1).Visible And mskRentOrg(1).Enabled Then
                  mskRentOrg(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
    End If
'    ผู้เช่า
      If txtRenterCode(0).Text <> "" And txtRenterCode(1).Text = "" Then
         txtRenterCode(1).Text = txtRenterCode(0).Text
         txtRenterName(1).Text = txtRenterName(0).Text
      End If
      
      If Not AccValidate_Renter_FromTo_ex(cboRenterType, txtRenterCode(0), txtRenterCode(1), txtRenterName(0), txtRenterName(1), "ผู้เช่า", "ผู้เช่า (ถึง)", , eERR, False, False) Then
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
'  วันที่หนังสืออ้างอิงการปิด
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblStartDate.Caption, lblStartDate.Caption & " (ถึง)", , , , eERR) Then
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
'   ค่าเช่าประจำเดือน / ปี
   mm = ""
   strMyFr = ""
   strMyTo = ""
   If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), mm)
      mm = Format$(Val(mm), "00")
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
      mm = Format$(Val(mm), "00")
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
   
   If Val(strMyFr) > Val(strMyTo) Then
         MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboMonth(0).Visible And cboMonth(0).Enabled Then
            cboMonth(0).SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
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
   Dim j As Integer
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   
   Dim sBudgetYear As String
   Dim sOrgID As String
   Dim sCloseDocNo As String
   Dim sRefDocNo As String
   Dim sDocDateFr As String
   Dim sDocDateTo As String
   Dim sMonthFr As String
   Dim sMonthTo As String
   Dim sYyyyMmFr As String
   Dim sYyyyMmTo As String
   Dim sOrgTask As String
   Dim sRenterType As String
   
   Dim pSumData() As String
   Dim sOldOrgName As String
   Dim clsSum As New clsSummation

   LoadData = False
   
   Select Case cboRenterType.listindex
      Case 0
         sRenterType = RENTER_TYPE_CODE_A
      Case 1
         sRenterType = RENTER_TYPE_CODE_B
      Case 2
         sRenterType = RENTER_TYPE_CODE_C
      Case 3
         sRenterType = RENTER_TYPE_CODE_D
   End Select
   
   Select Case cboOrgTask.listindex
      Case 0: sOrgTask = ""
      Case 1: sOrgTask = "B"
      Case 2: sOrgTask = "K"
      Case Else: sOrgTask = ""
   End Select
   
    If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), sMonthFr)
      sMonthFr = Format$(Val(sMonthFr), "00")
   End If
   
   If cboMonth(1).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(1), sMonthTo)
      sMonthTo = Format$(Val(sMonthTo), "00")
   End If
  
   If sMonthFr <> "" And sMonthTo = "" Then sMonthTo = sMonthFr
   If txtRentYear(0).Text <> "" And txtRentYear(1).Text = "" Then txtRentYear(1).Text = txtRentYear(0).Text
   
   sYyyyMmFr = txtRentYear(0).Text & sMonthFr
   sYyyyMmTo = txtRentYear(1).Text & sMonthTo
   
   sBudgetYear = txtYear.Text
   sOrgID = mskOrg.tag
   sCloseDocNo = txtCloseDocNo.Text
   sRefDocNo = txtRefDocNo.Text
   sDocDateFr = DateDMY2YMD(mskDate(0).Text)
   sDocDateTo = DateDMY2YMD(mskDate(1).Text)
   
   If sDocDateFr <> "" And sDocDateTo = "" Then sDocDateTo = sDocDateFr
      
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CLOSE_DOC_NO", sCloseDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", sRefDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", Unformat_Org(mskRentOrg(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", Unformat_Org(mskRentOrg(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", Trim(txtRenterCode(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", Trim(txtRenterCode(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", sDocDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", sOrgTask) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_FR", sYyyyMmFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_TO", sYyyyMmTo) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A2_SrhCloseInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = Val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   With cls
      If Not .Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      Call .SetValue(COL.C_CLOSE_DOC_NO, "CLOSE_DOC_NO")
      Call .SetValue(COL.C_CLOSE_DOC_DATE, "CLOSE_DOC_DATE")
      Call .SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
      Call .SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
      Call .SetValue(COL.C_REF_INV_DOC_NO, "REF_INV_DOC_NO")
      Call .SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
      Call .SetValue(COL.C_REF_DOC_DATE, "REF_DOC_DATE")
      Call .SetValue(COL.C_REASON_CLOSE, "REASON_CLOSE")
      Call .SetValue(COL.C_TOT_INV_AMT, "TOT_INV_AMT")
      Call .SetValue(COL.C_REMAIN_W_AMT, "REMAIN_W_AMT")
      Call .SetValue(COL.C_REMAIN_C_AMT, "REMAIN_C_AMT")
      Call .SetValue(COL.C_REMAIN_V_AMT, "REMAIN_V_AMT")
      Call .SetValue(COL.C_REMAIN_O_AMT, "REMAIN_O_AMT")
      Call .SetValue(COL.C_REMAIN_S_AMT, "REMAIN_S_AMT")
      Call .SetValue(COL.C_TOTAL_REMAIN, "TOTAL_REMAIN")
      Call .SetValue(COL.C_TOT_RCP_AMT, "TOT_RCP_AMT")
      Call .SetValue(COL.C_TOT_SEND_AMT, "TOT_SEND_AMT")
      Call .SetValue(COL.C_REMAIN_VAT_AMT, "REMAIN_VAT_AMT")
   
      Call clsSum.Init(COL.C_COUNT)
   
      For i = 0 To RowCount - 1
         pData(COL.C_CLOSE_DOC_NO) = .GetValue(COL.C_CLOSE_DOC_NO)
         pData(COL.C_CLOSE_DOC_DATE) = ThaiDate(.GetValue(COL.C_CLOSE_DOC_DATE))
         pData(COL.C_RENT_ORG_NAME) = .GetValue(COL.C_RENT_ORG_NAME)
         pData(COL.C_RENTER_NAME) = .GetValue(COL.C_RENTER_NAME)
         pData(COL.C_REF_INV_DOC_NO) = .GetValue(COL.C_REF_INV_DOC_NO)
         pData(COL.C_REF_DOC_NO) = .GetValue(COL.C_REF_DOC_NO)
         pData(COL.C_REF_DOC_DATE) = ThaiDate(.GetValue(COL.C_REF_DOC_DATE))
         pData(COL.C_REASON_CLOSE) = .GetValue(COL.C_REASON_CLOSE)
         pData(COL.C_TOT_INV_AMT) = Format_Money(.GetValue(COL.C_TOT_INV_AMT))
         pData(COL.C_REMAIN_W_AMT) = Format_Money(.GetValue(COL.C_REMAIN_W_AMT))
         pData(COL.C_REMAIN_C_AMT) = Format_Money(.GetValue(COL.C_REMAIN_C_AMT))
         pData(COL.C_REMAIN_V_AMT) = Format_Money(.GetValue(COL.C_REMAIN_V_AMT))
         pData(COL.C_REMAIN_O_AMT) = Format_Money(.GetValue(COL.C_REMAIN_O_AMT))
         pData(COL.C_REMAIN_S_AMT) = Format_Money(.GetValue(COL.C_REMAIN_S_AMT))
         pData(COL.C_TOTAL_REMAIN) = Format_Money(.GetValue(COL.C_TOTAL_REMAIN))
         pData(COL.C_TOT_RCP_AMT) = Format_Money(.GetValue(COL.C_TOT_RCP_AMT))
         pData(COL.C_TOT_SEND_AMT) = Format_Money(.GetValue(COL.C_TOT_SEND_AMT))
         pData(COL.C_REMAIN_VAT_AMT) = Format_Money(.GetValue(COL.C_REMAIN_VAT_AMT))
         
         If Not sOldOrgName = pData(COL.C_RENT_ORG_NAME) Then
            If Not sOldOrgName = "" Then
               ReDim pSumData(COL.C_COUNT) As String
               For j = COL.C_TOT_INV_AMT To COL.C_COUNT - 1
                  pSumData(j) = Format_Money(clsSum.GET_SUMMARY(j))
               Next j
               pSumData(COL.C_REASON_CLOSE) = "รวม"
               pSumData(COL.C_TOTAL_FLAG) = "O"
               mCArray.Add pSumData
               'just use for rest
               Call clsSum.GetGroupSummationAndReset("")
            End If
         End If
         
         Call clsSum.AddValues(pData)
         mCArray.Add pData
         
         sOldOrgName = pData(COL.C_RENT_ORG_NAME)
      Next i
   End With
   
   'รายการสุดท้าย
   ReDim pSumData(COL.C_COUNT) As String
   For j = COL.C_TOT_INV_AMT To COL.C_COUNT - 1
      pSumData(j) = Format_Money(clsSum.GET_SUMMARY(j))
   Next j
   pSumData(COL.C_REASON_CLOSE) = "รวม"
   pSumData(COL.C_TOTAL_FLAG) = "O"
   mCArray.Add pSumData
   'just use for rest
   Call clsSum.GetGroupSummationAndReset("")
   
   'รายการรวมทั้งสิ้น
   ReDim pSumData(COL.C_COUNT) As String
   For j = COL.C_TOT_INV_AMT To COL.C_COUNT - 1
      pSumData(j) = Format_Money(clsSum.GET_TOTAL_SUMMARY(j))
   Next j
   pSumData(COL.C_REASON_CLOSE) = "รวมทั้งสิ้น"
   pSumData(COL.C_TOTAL_FLAG) = "A"
   mCArray.Add pSumData
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Set clsSum = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set cls = Nothing
   Set clsSum = Nothing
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
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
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

Private Sub cboType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle
   
   txtRenterCode(0).Text = ""
   txtRenterName(0).Text = ""
   txtRenterCode(1).Text = ""
   txtRenterName(1).Text = ""
   
   If cboRenterType.listindex = 4 Then
      txtRenterCode(0).Locked = True
      cmdRenter(0).Enabled = False
      txtRenterCode(1).Locked = True
      cmdRenter(1).Enabled = False
   Else
      txtRenterCode(0).Locked = False
      cmdRenter(0).Enabled = True
      txtRenterCode(1).Locked = False
      cmdRenter(1).Enabled = True
   End If
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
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
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrg, txtOrgName) Then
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim sCondition As String
   
   Load frmPreview

   Set clsRpt.VSPrinter = frmPreview.mSVSP
   Set clsRpt.initGrid = mCGridEx
   clsRpt.set_SCREEN_ID = SCREEN_ID
   clsRpt.set_TITLE_NAME = TITLE_NAME
   clsRpt.SET_ORIENTATION = orLandscape
'   clsRpt.ColumnFormat = "4|4|5|5|4|4|4|5|3|3|3|3|3|3|3|3|3"
   clsRpt.ColumnFormat = "4|5|5|5|4|4|5|5|4|4|4|4|4|4|4|4|4|4|4"
'   clsRpt.ColumnAdjust = "0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0"
   clsRpt.ColumnAdjust = "0.9|0|0.9|0.9|0|0.9|0|0.9|0|0|0|0|0|0|0|0|0|0|0"
   
   sCondition = "เงื่อนไข: ปีงบประมาณ " & txtYear.Text
   If txtCloseDocNo.Text <> "" Then sCondition = sCondition & ", เลขที่หนังสืออ้างอิงการปิด: " & txtCloseDocNo.Text
   If txtRefDocNo.Text <> "" Then sCondition = sCondition & ", อ้างอิงใบแจ้งหนี้ / เพิ่มหนี้เลขที่: " & txtRefDocNo.Text
   If mskOrg.Text <> gConstOrgFormat Then sCondition = sCondition & ", ผู้ออกใบแจ้งหนี้: " & mskOrg.Text

   If mskRentOrg(0).Text <> gConstOrgFormat Then
       If mskRentOrg(1).Text <> gConstOrgFormat And mskRentOrg(1).Text <> mskRentOrg(0).Text Then
            sCondition = sCondition & ", ศูนย์ฯ ผู้ให้เช่า: " & mskRentOrg(0).Text & " ถึง " & mskRentOrg(1).Text
       Else
            sCondition = sCondition & ", ศูนย์ฯ ผู้ให้เช่า: " & mskRentOrg(0).Text & " " & txtRentOrgName(0).Text
       End If
   End If
   
   If cboRenterType.listindex <> 4 Then sCondition = sCondition & ", ประเภทผู้เช่า: " & cboRenterType.Text
   If txtRenterCode(0).Text <> "" Then
       If txtRenterCode(1).Text <> "" And txtRenterCode(1).Text <> txtRenterCode(0).Text Then
            sCondition = sCondition & ", ผู้เช่า: " & txtRenterCode(0).Text & " ถึง " & txtRenterCode(1).Text
       Else
            sCondition = sCondition & ", ผู้เช่า: " & txtRenterCode(0).Text & " " & txtRenterName(0).Text
       End If
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      sCondition = sCondition & ", วันที่หนังสืออ้างอิงการปิด " & mskDate(0).Text
      If mskDate(0).Text <> mskDate(1).Text Then
         sCondition = sCondition & " ถึง " & mskDate(1).Text
      End If
   End If
   
   sCondition = sCondition & ", ประเภทงาน: " & cboOrgTask.Text
   
   If cboMonth(0).Text <> "" Then
      sCondition = sCondition & ", ค่าเช่าประจำเดือน / ปี: " & cboMonth(0).Text & " " & txtRentYear(0).Text
      If cboMonth(1).Text <> "" And cboMonth(1).Text <> cboMonth(0).Text Then
         sCondition = sCondition & " ถึง " & cboMonth(1).Text & " " & txtRentYear(1).Text
      End If
   End If
       
   clsRpt.set_CONDITION = sCondition
   
         
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   If Not clsRpt.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboRenterType) Then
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

Private Sub cmdRentOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskRentOrg(Index), txtRentOrgName(Index)) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentOrg_Click")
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
      mLock.UnlockUI
      grdData.TabStop = False
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   grdData.TabStop = True
   cmdPrint.Enabled = True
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

'==================================== Button ====================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   mskOrg.tag = ""
   txtOrgName.Text = ""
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

   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
BEFORE_EXIT:
   Set cls = Nothing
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

Private Sub mskRentOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   mskRentOrg(Index).tag = ""
   txtRentOrgName(Index).Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskRentOrg(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskRentOrg(Index)) Then
      GoTo BEFORE_EXIT
   End If
   
   mskRentOrg(Index).Text = cls.org_fullcode
   mskRentOrg(Index).tag = cls.ORG_ID
   txtRentOrgName(Index).Text = cls.org_name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCloseDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCloseDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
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

Private Sub txtRenterCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If Not AccGetRenter(cboRenterType, txtRenterCode(Index), txtRenterName(Index), cls) Then
      GoTo BEFORE_EXIT
   End If
      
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
