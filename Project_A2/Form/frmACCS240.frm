VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS240 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7440
   ClientLeft      =   2010
   ClientTop       =   2490
   ClientWidth     =   12225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7440
   ScaleWidth      =   12225
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraTofile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1470
      TabIndex        =   18
      Top             =   6480
      Width           =   6645
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   345
         Left            =   6120
         TabIndex        =   20
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   19
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   21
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   17
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6525
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2475
         Index           =   0
         Left            =   60
         TabIndex        =   1
         Top             =   150
         Width           =   11565
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   4
            Left            =   7500
            Style           =   1  'Graphical
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   5
            Left            =   9390
            Style           =   1  'Graphical
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.ComboBox cboOrgTask 
            Height          =   315
            Left            =   6375
            Style           =   2  'Dropdown List
            TabIndex        =   51
            Top             =   1700
            Width           =   1500
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   1
            Left            =   7470
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   2055
            Width           =   3405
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
            Left            =   7065
            TabIndex        =   49
            Top             =   2050
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Index           =   1
            Left            =   6375
            TabIndex        =   48
            Top             =   2055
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2370
            Style           =   1  'Graphical
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   4335
            Style           =   1  'Graphical
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7470
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   1335
            Width           =   3405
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2370
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   1340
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   1965
            TabIndex        =   33
            Top             =   1340
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   7065
            TabIndex        =   32
            Top             =   1340
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   1
            Left            =   9330
            TabIndex        =   31
            Top             =   270
            Width           =   615
            _ExtentX        =   1085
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
            Left            =   7575
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   270
            Width           =   1485
         End
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   0
            Left            =   6210
            TabIndex        =   27
            Top             =   270
            Width           =   615
            _ExtentX        =   1085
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
            Left            =   4455
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   270
            Width           =   1485
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   1260
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   1700
            Width           =   2055
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   1965
            TabIndex        =   6
            Top             =   2050
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10290
            TabIndex        =   5
            Top             =   180
            Width           =   1170
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10290
            TabIndex        =   4
            Top             =   600
            Width           =   1170
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   4335
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2370
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   0
            Left            =   2370
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   2050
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
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Index           =   0
            Left            =   1260
            TabIndex        =   9
            Top             =   2055
            Width           =   705
            _ExtentX        =   1244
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
            Left            =   3210
            TabIndex        =   10
            Top             =   630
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
            Left            =   1260
            TabIndex        =   11
            Top             =   630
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2130
            TabIndex        =   23
            Top             =   270
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
            Index           =   0
            Left            =   1260
            TabIndex        =   34
            Top             =   1340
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
            Left            =   6375
            TabIndex        =   35
            Top             =   1335
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   1260
            TabIndex        =   43
            Top             =   990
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
            Left            =   3210
            TabIndex        =   44
            Top             =   990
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
         Begin EMS.SmartTextBox txtRecBgYear 
            Height          =   315
            Left            =   8250
            TabIndex        =   53
            Top             =   623
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
            Index           =   5
            Left            =   8250
            TabIndex        =   57
            Top             =   990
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
            Left            =   6375
            TabIndex        =   58
            Top             =   990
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
         Begin VB.Label lblRecDateTo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   7995
            TabIndex        =   60
            Top             =   1050
            Width           =   180
         End
         Begin VB.Label lblRecDateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เงินเข้าคลัง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5220
            TabIndex        =   59
            Top             =   1050
            Width           =   1095
         End
         Begin VB.Label lblRecBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่เงินเข้ากระทรวงการคลัง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5475
            TabIndex        =   54
            Top             =   683
            Width           =   2655
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทงาน"
            Height          =   195
            Left            =   5460
            TabIndex        =   52
            Top             =   1755
            Width           =   855
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   6000
            TabIndex        =   47
            Top             =   2115
            Width           =   315
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   375
            TabIndex        =   46
            Top             =   1043
            Width           =   795
         End
         Begin VB.Label lblDocDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   2955
            TabIndex        =   45
            Top             =   1043
            Width           =   180
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทผู้เช่า"
            Height          =   195
            Left            =   195
            TabIndex        =   39
            Top             =   1760
            Width           =   975
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            Height          =   195
            Left            =   105
            TabIndex        =   37
            Top             =   1400
            Width           =   1065
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   5850
            TabIndex        =   36
            Top             =   1395
            Width           =   465
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงเดือน"
            Height          =   195
            Left            =   6930
            TabIndex        =   30
            Top             =   330
            Width           =   585
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   9060
            TabIndex        =   29
            Top             =   330
            Width           =   165
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำเดือน"
            Height          =   195
            Left            =   3120
            TabIndex        =   26
            Top             =   330
            Width           =   1275
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   6000
            TabIndex        =   25
            Top             =   330
            Width           =   105
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   270
            TabIndex        =   22
            Top             =   330
            Width           =   1740
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   14
            Top             =   2110
            Width           =   360
         End
         Begin VB.Label lblStartDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่แจ้งหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   345
            TabIndex        =   13
            Top             =   690
            Width           =   825
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   2955
            TabIndex        =   12
            Top             =   690
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3765
         Left            =   60
         TabIndex        =   15
         Top             =   2640
         Width           =   11580
         _ExtentX        =   20426
         _ExtentY        =   6641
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
         FormatStyle(1)  =   "frmACCS240.frx":0000
         FormatStyle(2)  =   "frmACCS240.frx":015C
         FormatStyle(3)  =   "frmACCS240.frx":020C
         FormatStyle(4)  =   "frmACCS240.frx":02C0
         FormatStyle(5)  =   "frmACCS240.frx":0398
         FormatStyle(6)  =   "frmACCS240.frx":0450
         FormatStyle(7)  =   "frmACCS240.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS240.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8220
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS240"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS240"
Private Const SCREEN_ID = "ACCS240"
Private Const TITLE_NAME = " สืบค้นข้อมูลทะเบียนสรุปการแจ้งหนี้และรับเงินค่าเช่าเครื่องจักรกล"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private mErrCode As Long
Private clsRpt As clsPrintGrid
Private ColumnName() As String


Private Enum COL
   C_NO
   C_RENT_ORG_NAME
   C_RENTER_NAME
   C_W_AMT
   C_C_AMT
   C_V_AMT
   C_O_AMT
   C_S_AMT
   C_VAT_AMT
   C_TOTAL_AMT
   C_SEND_AMT
   C_RECOUP_AMT
   C_REMAIN_AMT
   C_REMARK_PAY
   C_ORDER_NO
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
   
   cboRenterType.Enabled = True
   cboRenterType.TabStop = True
   
   txtRenterCode(0).Enabled = True
   txtRenterCode(0).TabStop = True
   txtRenterCode(0).alignment = vbCenter
   txtRenterCode(0).InputStyle = eNormal
   txtRenterCode(0).MaxLength = 5
   txtRenterCode(0).MaxValue = 0
   cmdRenter(0).TabStop = True
   txtRenterName(0).Enabled = False
   txtRenterName(0).TabStop = False
      
   txtRenterCode(1).Enabled = True
   txtRenterCode(1).TabStop = True
   txtRenterCode(1).alignment = vbCenter
   txtRenterCode(1).InputStyle = eNormal
   txtRenterCode(1).MaxLength = 5
   txtRenterCode(1).MaxValue = 0
   cmdRenter(1).TabStop = True
   txtRenterName(1).Enabled = False
   txtRenterName(1).TabStop = False
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Mask = gConstMskDateFormat
      mskDate(i).Text = gConstMskDate
      mskDate(i).Enabled = True
      mskDate(i).TabStop = True
      cmdDate(i).TabStop = True
   Next i
   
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
   ' row 1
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

   ' row 2, 3 left
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
    ' row 2, 3 right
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
   ' row 4
   mskOrg(0).TabIndex = Index
   Index = Index + 1
   cmdOrg(0).TabIndex = Index
   Index = Index + 1
   mskOrg(1).TabIndex = Index
   Index = Index + 1
   cmdOrg(1).TabIndex = Index
   Index = Index + 1
   ' row 5
   cboRenterType.TabIndex = Index
   Index = Index + 1
   cboOrgTask.TabIndex = Index
   Index = Index + 1
   'row 6
   txtRenterCode(0).TabIndex = Index
   Index = Index + 1
   cmdRenter(0).TabIndex = Index
   Index = Index + 1
   txtRenterCode(1).TabIndex = Index
   Index = Index + 1
   cmdRenter(1).TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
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
   
  For i = 0 To cboMonth.count - 1
         cboMonth(i).Clear
         Call LoadComboMonth(cboMonth(i))
         Call cboMonth(i).AddItem("", 0)
   Next i
   
   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.AddItem "ทั้งหมด"
   cboRenterType.listindex = 4
   
   cboOrgTask.Clear
   cboOrgTask.AddItem "ทั้งหมด"
   cboOrgTask.AddItem "งานบำรุง"
   cboOrgTask.AddItem "งานก่อสร้าง"
   cboOrgTask.listindex = 0
   
   txtYear.Text = gUser.Default_Budget_Year
   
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set clsRpt = New clsPrintGrid
   Dim fmtCon As JSFmtConditions

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯ ผู้ให้เช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินแจ้งหนี้รหัส W", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินแจ้งหนี้รหัส  C", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินแจ้งหนี้รหัส  V", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินแจ้งหนี้รหัส O", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินแจ้งหนี้รหัส S", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินภาษี", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมแจ้งหนี้ทั้งสิ้น", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับชำระเป็นเงิน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หักกลบลบหนี้เป็นเงิน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือจากแจ้งหนี้", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เรียงตาม", 0, jgexAlignRight, , , False)
     
   m_TotalWidth = 29
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

ReDim ColumnName(COL.C_COUNT) As String
   ColumnName(COL.C_NO) = "ลำดับที่"
   ColumnName(COL.C_RENT_ORG_NAME) = "ศูนย์ฯ ผู้ให้เช่า"
   ColumnName(COL.C_RENTER_NAME) = "ผู้เช่า"
   ColumnName(COL.C_W_AMT) = "จำนวนเงินแจ้งหนี้รหัส W"
   ColumnName(COL.C_C_AMT) = "จำนวนเงินแจ้งหนี้รหัส C"
   ColumnName(COL.C_V_AMT) = "จำนวนเงินแจ้งหนี้รหัส V"
   ColumnName(COL.C_O_AMT) = "จำนวนเงินแจ้งหนี้รหัส O"
   ColumnName(COL.C_S_AMT) = "จำนวนเงินแจ้งหนี้รหัส S"
   ColumnName(COL.C_VAT_AMT) = "จำนวนเงินภาษี"
   ColumnName(COL.C_TOTAL_AMT) = "รวมแจ้งหนี้ทั้งสิ้น"
   ColumnName(COL.C_SEND_AMT) = "รับชำระเป็นเงิน"
   ColumnName(COL.C_RECOUP_AMT) = "หักกลบลบหนี้เป็นเงิน"
   ColumnName(COL.C_REMAIN_AMT) = "คงเหลือจากแจ้งหนี้"
   ColumnName(COL.C_REMARK_PAY) = "หมายเหตุ"
   
   Set fmtCon = grdData.FmtConditions
   With fmtCon
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "2").FormatStyle
         .BackColor = &HC0FFFF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "3").FormatStyle
         .BackColor = &HC0E0FF
         .FontBold = True
         .TextAlignment = jgexAlignRight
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
   cboOrgTask.listindex = 0
   txtRecBgYear.Text = ""
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Text = gConstMskDate
   Next i
   
   For i = 0 To cboMonth.count - 1
      cboMonth(i).listindex = 0
      txtRentYear(i).Text = ""
   Next i
   
   cboRenterType.listindex = 4
   
    For i = 0 To 1
      'ศูนย์ผู้ให้เช่า
      mskOrg(i).Text = gConstOrgFormat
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
   
   cmdPrint.Enabled = False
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
   
   If Not AccValidate_Lengh(txtRecBgYear.Text, lblRecBgYear.Caption, 4, 4, False) Then
      mLock.UnlockUI
      If txtRecBgYear.Visible And txtRecBgYear.Enabled Then
         txtRecBgYear.SetFocus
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
   
   '==== ศูนย์ฯ ผู้ให้เช่า
    If mskOrg(0).Text <> gConstOrgFormat And mskOrg(1).Text = gConstOrgFormat Then mskOrg(1).Text = mskOrg(0).Text
    If txtOrgName(0).Text <> "" And txtOrgName(1).Text = "" Then txtOrgName(1).Text = txtOrgName(0).Text
       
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
   
    '==== วันที่แจ้งหนี้ =========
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
   Dim sRENTER_ID As String
   Dim sDOC_TYPE_DATE_FROM As String
   Dim sDOC_TYPE_DATE_TO As String
   Dim sDocDateFr As String
   Dim sDocDateTo As String
   Dim sMonthFr As String
   Dim sMonthTo As String
   Dim sOrgTask As String
   Dim orderNo As String
   Dim sumStr As String
   Dim tmpData As String
   
   Dim clsSum As New clsSummation
   
   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   
   Select Case cboRenterType.listindex
      Case 0
         sRENTER_TYPE = RENTER_TYPE_CODE_A
      Case 1
         sRENTER_TYPE = RENTER_TYPE_CODE_B
      Case 2
         sRENTER_TYPE = RENTER_TYPE_CODE_C
      Case 3
         sRENTER_TYPE = RENTER_TYPE_CODE_D
   End Select
   
   Select Case cboOrgTask.listindex
      Case 0: sOrgTask = ""
      Case 1: sOrgTask = "B"   ' งานบำรุง
      Case 2: sOrgTask = "K"   ' งานก่อสร้าง
      Case Else: sOrgTask = ""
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
   If txtRentYear(0).Text <> "" And txtRentYear(1).Text = "" Then txtRentYear(1).Text = txtRentYear(0).Text
    
   sDOC_TYPE_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   sDOC_TYPE_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   sDocDateFr = DateDMY2YMD(mskDate(2).Text)
   sDocDateTo = DateDMY2YMD(mskDate(3).Text)
   
   If sDOC_TYPE_DATE_TO = gConstMskDate Then sDOC_TYPE_DATE_TO = sDOC_TYPE_DATE_FROM
   If sDocDateTo = gConstMskDate Then sDocDateTo = sDocDateFr
  
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If sDOC_TYPE_DATE_FROM <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE_DATE_FROM", sDOC_TYPE_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   If sDOC_TYPE_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE_DATE_TO", sDOC_TYPE_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   If sDocDateFr <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", sDocDateFr) Then GoTo BEFORE_EXIT
   End If
   If sDocDateTo <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MM_FR", sMonthFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MM_TO", sMonthTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YY_FR", Trim(txtRentYear(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YY_TO", Trim(txtRentYear(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", Unformat_Org(mskOrg(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", Unformat_Org(mskOrg(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRENTER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", Trim(txtRenterCode(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", Trim(txtRenterCode(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", sOrgTask) Then GoTo BEFORE_EXIT

   '== ปีงบประมาณที่เงินเข้ากระทรวงการคลัง, วันที่เงินเข้าคลัง, ถึงวันที่
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", Trim(txtRecBgYear.Text)) Then GoTo BEFORE_EXIT
   If mskDate(4).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", DateDMY2YMD(mskDate(4).Text)) Then GoTo BEFORE_EXIT
   End If
   If mskDate(5).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", DateDMY2YMD(mskDate(5).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A2_SrhRentReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_W_AMT, "W_AMT")
   Call cls.SetValue(COL.C_C_AMT, "C_AMT")
   Call cls.SetValue(COL.C_V_AMT, "V_AMT")
   Call cls.SetValue(COL.C_O_AMT, "O_AMT")
   Call cls.SetValue(COL.C_S_AMT, "S_AMT")
   Call cls.SetValue(COL.C_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.C_RECOUP_AMT, "RECOUP_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.C_REMARK_PAY, "REMARK_PAY")
   Call cls.SetValue(COL.C_ORDER_NO, "DATA_GROUP")
   
   Call clsSum.Init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      orderNo = ""
      orderNo = cls.GetValue(COL.C_ORDER_NO)
      
      If orderNo = "2" Then
         tmpData = cls.GetValue(COL.C_RENT_ORG_NAME)
         tmpData = cls.GetValue(COL.C_RENTER_NAME)
         pData(COL.C_NO) = ""
         pData(COL.C_RENT_ORG_NAME) = ""
         pData(COL.C_RENTER_NAME) = "รวม"
      Else
         seq = seq + 1
         pData(COL.C_NO) = seq
         pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
         pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      End If
      
      pData(COL.C_W_AMT) = Format_Money(cls.GetValue(COL.C_W_AMT))
      pData(COL.C_C_AMT) = Format_Money(cls.GetValue(COL.C_C_AMT))
      pData(COL.C_V_AMT) = Format_Money(cls.GetValue(COL.C_V_AMT))
      pData(COL.C_O_AMT) = Format_Money(cls.GetValue(COL.C_O_AMT))
      pData(COL.C_S_AMT) = Format_Money(cls.GetValue(COL.C_S_AMT))
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_SEND_AMT) = Format_Money(cls.GetValue(COL.C_SEND_AMT))
      pData(COL.C_RECOUP_AMT) = Format_Money(cls.GetValue(COL.C_RECOUP_AMT))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_REMAIN_AMT))
      pData(COL.C_VAT_AMT) = Format_Money(cls.GetValue(COL.C_VAT_AMT))
      pData(COL.C_REMARK_PAY) = cls.GetValue(COL.C_REMARK_PAY)
      pData(COL.C_ORDER_NO) = orderNo
      
      If StrComp(orderNo, "2") = 0 Then
         Call clsSum.AddValues(pData)
      End If
      
      mCArray.Add pData
   Next i
   
   mCArray.Add clsSum.GetSummation("||รวมทั้งสิ้น|{M}|{M}|{M}|{M}|{M}|{M}|{M}|{M}|{M}|{M}|{M}|3", True, True)
  
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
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

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
   If cboRenterType.listindex = 4 Then
      txtRenterCode(0).Text = ""
      txtRenterCode(0).Locked = True
      cmdRenter(0).Enabled = False
      txtRenterCode(1).Text = ""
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

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
      cmdPrint.Enabled = True
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      cmdPrint.Enabled = False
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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
'On Error GoTo ErrHandle
'
'   Dim sCondition As String
'
'   Load frmPreview
'
'   Set clsRpt.VSPrinter = frmPreview.mSVSP
'   Set clsRpt.initGrid = mCGridEX
'   clsRpt.set_SCREEN_ID = SCREEN_ID
'   clsRpt.set_TITLE_NAME = TITLE_NAME
'   clsRpt.SET_ORIENTATION = orLandscape
'
'   clsRpt.ColumnFormat = "3|9|9|6|6|6|6|6|6|6|6|6"
'   clsRpt.ColumnAdjust = "0|0.9|0.9|0|0|0|0|0|0|0|0|0"
'
'   sCondition = "เงื่อนไข: ปีงบประมาณ " & txtYear.Text
'
'   If cboOrgTask.Text <> "ทั้งหมด" Then sCondition = sCondition & ", ประเภทงาน: " & cboOrgTask.Text
'
'   If cboRenterType.listindex <> 4 Then
'      sCondition = sCondition & ", ประเภทผู้เช่า: " & cboRenterType.Text
'   End If
'
'   If mskDate(0).Text <> gConstMskDate Then
'      sCondition = sCondition & ", วันที่แจ้งหนี้: " & mskDate(0).Text
'      If mskDate(0).Text <> mskDate(1).Text Then
'         sCondition = sCondition & " ถึง " & mskDate(1).Text
'      End If
'   End If
'
'   If mskDate(2).Text <> gConstMskDate Then
'      sCondition = sCondition & ", วันที่หนังสือ: " & mskDate(2).Text
'      If mskDate(2).Text <> mskDate(3).Text Then
'         sCondition = sCondition & " ถึง " & mskDate(3).Text
'      End If
'   End If
'
'    If cboMonth(0).Text <> "" Then
'        sCondition = sCondition & ", ค่าเช่าประจำเดือน / ปี: " & cboMonth(0).Text & " " & txtRentYear(0).Text
'        If cboMonth(1).Text <> "" And cboMonth(1).Text <> cboMonth(0).Text Then
'            sCondition = sCondition & " ถึง " & cboMonth(1).Text & " " & txtRentYear(1).Text
'        End If
'   End If
'
'   If mskOrg(0).Text <> gConstOrgFormat Then
'       If mskOrg(1).Text <> gConstOrgFormat And mskOrg(1).Text <> mskOrg(0).Text Then
'          sCondition = sCondition & ", ศูนย์ฯ ผู้ให้เช่า: " & mskOrg(0).Text & " - " & mskOrg(1).Text
'       Else
'         sCondition = sCondition & ", ศูนย์ฯ ผู้ให้เช่า: " & mskOrg(0).Text & " " & txtOrgName(0).Text
'       End If
'   End If
'
'   If cboRenterType.listindex <> 4 Then sCondition = sCondition & ", ประเภทผู้เช่า: " & cboRenterType.Text
'
'  If txtRenterCode(0).Text <> "" Then
'       If txtRenterCode(1).Text <> "" And txtRenterCode(1).Text <> txtRenterCode(0).Text Then
'          sCondition = sCondition & ", ผู้เช่า: " & txtRenterCode(0).Text & " - " & txtRenterCode(1).Text
'       Else
'         sCondition = sCondition & ", ผู้เช่า: " & txtRenterCode(0).Text & " " & txtRenterName(0).Text
'       End If
'   End If
'
'   clsRpt.set_CONDITION = sCondition
'
'   If chkToFile.value Then
'      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
'      frmPreview.mSVSP.SaveFile = True
'      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
'      Call frmPreview.mSVSP.OpenSaveFile
'   Else
'      frmPreview.mSVSP.SaveFile = False
'   End If
'
'   If Not clsRpt.Previews(mErrCode) Then GoTo BEFORE_EXIT
'
'   Call Openform_Child(frmPreview, frmMain.hwnd, True)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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

   If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboRenterType, cls) Then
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
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
'   cmdPrint.Enabled = True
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

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If

   If txtRenterCode(Index).Text = "" Then
      GoTo BEFORE_EXIT
   End If

   If Not AccGetRenter(cboRenterType, txtRenterCode(Index), txtRenterName(Index), cls) Then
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

Private Sub txtRentYear_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRentYear(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_GotFocus")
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
