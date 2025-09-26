VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSMA03 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   16005
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   16740
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   16005
   ScaleWidth      =   16740
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A11, A12"
      Height          =   2700
      Index           =   7
      Left            =   5160
      TabIndex        =   154
      Top             =   12480
      Width           =   5055
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   15
         Left            =   1920
         TabIndex        =   133
         Top             =   1800
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   310
         Index           =   14
         Left            =   1920
         TabIndex        =   122
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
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
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   15
         Left            =   2700
         TabIndex        =   134
         TabStop         =   0   'False
         Top             =   1800
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   15
         Left            =   2700
         TabIndex        =   128
         TabStop         =   0   'False
         Top             =   1080
         Width           =   315
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   14
         Left            =   2700
         TabIndex        =   131
         TabStop         =   0   'False
         Top             =   1440
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   14
         Left            =   2700
         TabIndex        =   126
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin VB.ComboBox cboPeriod 
         Height          =   315
         Index           =   14
         Left            =   4170
         Style           =   2  'Dropdown List
         TabIndex        =   123
         Top             =   360
         Width           =   795
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   14
         Left            =   1920
         TabIndex        =   125
         Top             =   720
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   15
         Left            =   1920
         TabIndex        =   124
         Top             =   1080
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   14
         Left            =   1920
         TabIndex        =   130
         Top             =   1440
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   14
         Left            =   3060
         TabIndex        =   127
         Top             =   720
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   15
         Left            =   3060
         TabIndex        =   129
         Top             =   1080
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   14
         Left            =   3060
         TabIndex        =   132
         Top             =   1440
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   15
         Left            =   3060
         TabIndex        =   135
         Top             =   1800
         Width           =   1875
         _ExtentX        =   3307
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
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Left            =   660
         TabIndex        =   155
         Top             =   1860
         Width           =   1215
      End
      Begin VB.Label lblOrgTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1695
         TabIndex        =   160
         Top             =   1110
         Width           =   180
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทวัสดุสำนักงาน จาก"
         Height          =   195
         Left            =   60
         TabIndex        =   159
         Top             =   1500
         Width           =   1815
      End
      Begin VB.Label lblOrgFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   158
         Top             =   750
         Width           =   1575
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำงวด"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   3390
         TabIndex        =   157
         Top             =   420
         Width           =   735
      End
      Begin VB.Label Label31 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1005
         TabIndex        =   156
         Top             =   420
         Width           =   870
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A10 - ทะเบียนใบสั่งซื้อ"
      Height          =   2655
      Index           =   6
      Left            =   30
      TabIndex        =   109
      Top             =   12510
      Visible         =   0   'False
      Width           =   5055
      Begin VB.CheckBox chkFull 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แบบเต็ม"
         Height          =   255
         Left            =   2940
         TabIndex        =   161
         Top             =   390
         Width           =   1575
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   13
         Left            =   4560
         Style           =   1  'Graphical
         TabIndex        =   121
         TabStop         =   0   'False
         Top             =   1440
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   12
         Left            =   2580
         Style           =   1  'Graphical
         TabIndex        =   120
         TabStop         =   0   'False
         Top             =   1440
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   13
         Left            =   2580
         TabIndex        =   116
         TabStop         =   0   'False
         Top             =   1080
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   12
         Left            =   2580
         TabIndex        =   110
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Index           =   12
         Left            =   1800
         TabIndex        =   111
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   12
         Left            =   2940
         TabIndex        =   112
         TabStop         =   0   'False
         Top             =   720
         Width           =   1995
         _ExtentX        =   3519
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   12
         Left            =   1800
         TabIndex        =   113
         Top             =   720
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   13
         Left            =   2940
         TabIndex        =   117
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1995
         _ExtentX        =   3519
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   13
         Left            =   1800
         TabIndex        =   118
         Top             =   1080
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   12
         Left            =   1500
         TabIndex        =   136
         Top             =   1440
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   13
         Left            =   3480
         TabIndex        =   137
         Top             =   1440
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3210
         TabIndex        =   108
         Top             =   1500
         Width           =   180
      End
      Begin VB.Label Label27 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   780
         TabIndex        =   138
         Top             =   1500
         Width           =   630
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1545
         TabIndex        =   119
         Top             =   1140
         Width           =   180
      End
      Begin VB.Label Label28 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   115
         Top             =   780
         Width           =   1575
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   855
         TabIndex        =   114
         Top             =   390
         Width           =   870
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A07"
      Height          =   2655
      Index           =   4
      Left            =   5130
      TabIndex        =   89
      Top             =   9810
      Visible         =   0   'False
      Width           =   5055
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   9
         Left            =   2640
         TabIndex        =   94
         TabStop         =   0   'False
         Top             =   727
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   8
         Left            =   2640
         TabIndex        =   93
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   9
         Left            =   4560
         Style           =   1  'Graphical
         TabIndex        =   92
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   8
         Left            =   2640
         Style           =   1  'Graphical
         TabIndex        =   91
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Index           =   8
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   90
         Top             =   1440
         Width           =   1515
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   8
         Left            =   3000
         TabIndex        =   95
         TabStop         =   0   'False
         Top             =   360
         Width           =   1935
         _ExtentX        =   3413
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   8
         Left            =   1860
         TabIndex        =   96
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   9
         Left            =   3000
         TabIndex        =   97
         TabStop         =   0   'False
         Top             =   720
         Width           =   1935
         _ExtentX        =   3413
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   9
         Left            =   1860
         TabIndex        =   98
         Top             =   727
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   8
         Left            =   1560
         TabIndex        =   99
         Top             =   1080
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   9
         Left            =   3480
         TabIndex        =   100
         Top             =   1080
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1605
         TabIndex        =   105
         Top             =   780
         Width           =   180
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   104
         Top             =   420
         Width           =   1575
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3180
         TabIndex        =   103
         Top             =   1133
         Width           =   180
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   810
         TabIndex        =   102
         Top             =   1133
         Width           =   630
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1020
         TabIndex        =   101
         Top             =   1500
         Width           =   465
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A02, A03"
      Height          =   2655
      Index           =   1
      Left            =   5130
      TabIndex        =   73
      Top             =   7110
      Visible         =   0   'False
      Width           =   5055
      Begin VB.CommandButton cmdOfficeMat 
         Caption         =   "..."
         Height          =   315
         Index           =   2
         Left            =   2715
         TabIndex        =   145
         TabStop         =   0   'False
         Top             =   1800
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   2
         Left            =   2715
         TabIndex        =   78
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   2
         Left            =   2715
         TabIndex        =   76
         TabStop         =   0   'False
         Top             =   1080
         Width           =   315
      End
      Begin VB.ComboBox cboPeriod 
         Height          =   315
         Index           =   2
         Left            =   4170
         Style           =   2  'Dropdown List
         TabIndex        =   75
         Top             =   360
         Width           =   795
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   3
         Left            =   2715
         TabIndex        =   74
         TabStop         =   0   'False
         Top             =   1440
         Width           =   315
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Index           =   2
         Left            =   1920
         TabIndex        =   77
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   2
         Left            =   1920
         TabIndex        =   79
         Top             =   720
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   3
         Left            =   3075
         TabIndex        =   80
         TabStop         =   0   'False
         Top             =   1440
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   2
         Left            =   3075
         TabIndex        =   81
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   2
         Left            =   1920
         TabIndex        =   82
         Top             =   1080
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   3
         Left            =   1920
         TabIndex        =   83
         Top             =   1440
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtOfficeMatCode 
         Height          =   315
         Index           =   2
         Left            =   1920
         TabIndex        =   146
         Top             =   1800
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtOfficeMatName 
         Height          =   315
         Index           =   2
         Left            =   3075
         TabIndex        =   147
         TabStop         =   0   'False
         Top             =   1800
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   2
         Left            =   3075
         TabIndex        =   149
         TabStop         =   0   'False
         Top             =   720
         Width           =   1875
         _ExtentX        =   3307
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
      Begin VB.Label lblOfficeMat 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   270
         TabIndex        =   148
         Top             =   1830
         Width           =   1590
      End
      Begin VB.Label lblorgid 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   615
         TabIndex        =   88
         Top             =   795
         Width           =   1260
      End
      Begin VB.Label lblyear2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1005
         TabIndex        =   87
         Top             =   420
         Width           =   870
      End
      Begin VB.Label lblToorgid 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทวัสดุสำนักงาน จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   60
         TabIndex        =   86
         Top             =   1140
         Width           =   1815
      End
      Begin VB.Label lblPeriod 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำงวด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   3390
         TabIndex        =   85
         Top             =   420
         Width           =   705
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1695
         TabIndex        =   84
         Top             =   1500
         Width           =   180
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A01"
      Height          =   2655
      Index           =   0
      Left            =   30
      TabIndex        =   62
      Top             =   7110
      Visible         =   0   'False
      Width           =   5055
      Begin VB.CommandButton cmdOfficeMat 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2715
         TabIndex        =   139
         TabStop         =   0   'False
         Top             =   1080
         Width           =   315
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2715
         TabIndex        =   65
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Index           =   0
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   64
         Top             =   1800
         Width           =   1635
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   2715
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   0
         Left            =   3075
         TabIndex        =   66
         TabStop         =   0   'False
         Top             =   360
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   1
         Left            =   3075
         TabIndex        =   67
         TabStop         =   0   'False
         Top             =   720
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   0
         Left            =   1920
         TabIndex        =   68
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   1
         Left            =   1920
         TabIndex        =   69
         Top             =   720
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtOfficeMatCode 
         Height          =   315
         Index           =   0
         Left            =   1920
         TabIndex        =   140
         Top             =   1080
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtOfficeMatName 
         Height          =   315
         Index           =   0
         Left            =   3075
         TabIndex        =   141
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtMatName 
         Height          =   315
         Index           =   0
         Left            =   1920
         TabIndex        =   142
         Top             =   1440
         Width           =   3030
         _ExtentX        =   5345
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
      Begin VB.Label lblOfficeMat 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   270
         TabIndex        =   144
         Top             =   1110
         Width           =   1590
      End
      Begin VB.Label lblMatName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   720
         TabIndex        =   143
         Top             =   1500
         Width           =   1140
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทวัสดุสำนักงาน จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   60
         TabIndex        =   72
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1695
         TabIndex        =   71
         Top             =   720
         Width           =   180
      End
      Begin VB.Label lbltype 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1380
         TabIndex        =   70
         Top             =   1875
         Width           =   465
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A08, A09"
      Height          =   2655
      Index           =   5
      Left            =   10230
      TabIndex        =   49
      Top             =   9810
      Visible         =   0   'False
      Width           =   5055
      Begin VB.ComboBox cboPeriod 
         Height          =   315
         Index           =   10
         Left            =   4170
         Style           =   2  'Dropdown List
         TabIndex        =   52
         Top             =   360
         Width           =   795
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   10
         Left            =   2640
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   1125
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   10
         Left            =   2640
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Index           =   10
         Left            =   1860
         TabIndex        =   53
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   10
         Left            =   3000
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   750
         Width           =   1935
         _ExtentX        =   3413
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   10
         Left            =   1860
         TabIndex        =   55
         Top             =   750
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   10
         Left            =   3000
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   1125
         Width           =   1935
         _ExtentX        =   3413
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
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   10
         Left            =   1860
         TabIndex        =   57
         Top             =   1125
         Width           =   735
         _ExtentX        =   1296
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
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   945
         TabIndex        =   61
         Top             =   420
         Width           =   870
      End
      Begin VB.Label lblPeriod 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำงวด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   10
         Left            =   3390
         TabIndex        =   60
         Top             =   420
         Width           =   705
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   315
         TabIndex        =   59
         Top             =   1185
         Width           =   1500
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   555
         TabIndex        =   58
         Top             =   810
         Width           =   1260
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A04, A05"
      Height          =   2655
      Index           =   2
      Left            =   10230
      TabIndex        =   26
      Top             =   7110
      Width           =   5055
      Begin VB.CommandButton cmdOfficeMat 
         Caption         =   "..."
         Height          =   315
         Index           =   4
         Left            =   2715
         TabIndex        =   150
         TabStop         =   0   'False
         Top             =   1800
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   4
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   2160
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   5
         Left            =   4560
         Style           =   1  'Graphical
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   2160
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   4
         Left            =   2715
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   5
         Left            =   2715
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   5
         Left            =   2715
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   1440
         Width           =   315
      End
      Begin VB.CommandButton cmdFindMatType 
         Caption         =   "..."
         Height          =   300
         Index           =   4
         Left            =   2715
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   1080
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   4
         Left            =   1605
         TabIndex        =   33
         Top             =   2160
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   5
         Left            =   3450
         TabIndex        =   34
         Top             =   2160
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   4
         Left            =   3075
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   360
         Width           =   1875
         _ExtentX        =   3307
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   4
         Left            =   1920
         TabIndex        =   36
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   5
         Left            =   3075
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   720
         Width           =   1875
         _ExtentX        =   3307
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   5
         Left            =   1920
         TabIndex        =   38
         Top             =   720
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   5
         Left            =   3075
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   1440
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Index           =   4
         Left            =   3075
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   1080
         Width           =   1875
         _ExtentX        =   3307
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
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   4
         Left            =   1920
         TabIndex        =   41
         Top             =   1080
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Index           =   5
         Left            =   1920
         TabIndex        =   42
         Top             =   1440
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtOfficeMatCode 
         Height          =   315
         Index           =   4
         Left            =   1920
         TabIndex        =   151
         Top             =   1800
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtOfficeMatName 
         Height          =   315
         Index           =   4
         Left            =   3075
         TabIndex        =   152
         TabStop         =   0   'False
         Top             =   1800
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin VB.Label lblOfficeMat 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   270
         TabIndex        =   153
         Top             =   1830
         Width           =   1590
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   48
         Top             =   2205
         Width           =   630
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3210
         TabIndex        =   47
         Top             =   2205
         Width           =   180
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   300
         TabIndex        =   46
         Top             =   420
         Width           =   1575
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1695
         TabIndex        =   45
         Top             =   780
         Width           =   180
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1695
         TabIndex        =   44
         Top             =   1500
         Width           =   180
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทวัสดุสำนักงาน จาก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   60
         TabIndex        =   43
         Top             =   1140
         Width           =   1815
      End
   End
   Begin VB.Frame Frame 
      BackColor       =   &H00C0FFFF&
      Caption         =   "A06"
      Height          =   2655
      Index           =   3
      Left            =   30
      TabIndex        =   11
      Top             =   9810
      Visible         =   0   'False
      Width           =   5055
      Begin VB.ComboBox cboFlagRequest 
         Height          =   315
         Index           =   6
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1080
         Width           =   3165
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   6
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   720
         Width           =   1635
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   6
         Left            =   2580
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1440
         Width           =   315
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   7
         Left            =   2580
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1800
         Width           =   315
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Index           =   6
         Left            =   1800
         TabIndex        =   16
         Top             =   360
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   6
         Left            =   2940
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1440
         Width           =   1995
         _ExtentX        =   3519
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   6
         Left            =   1800
         TabIndex        =   18
         Top             =   1440
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   7
         Left            =   2940
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   1800
         Width           =   1995
         _ExtentX        =   3519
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   7
         Left            =   1800
         TabIndex        =   20
         Top             =   1800
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทการขอซื้อ/จ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   25
         Top             =   1140
         Width           =   1515
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   855
         TabIndex        =   24
         Top             =   420
         Width           =   870
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "เดือน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1335
         TabIndex        =   23
         Top             =   780
         Width           =   390
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1545
         TabIndex        =   22
         Top             =   1860
         Width           =   180
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   150
         TabIndex        =   21
         Top             =   1500
         Width           =   1575
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7035
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   11655
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   735
         Left            =   6240
         TabIndex        =   106
         Top             =   150
         Width           =   5235
         Begin VB.Label lblReport 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00BB5500&
            Height          =   525
            Left            =   90
            TabIndex        =   107
            Top             =   150
            Width           =   5100
         End
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   6540
         TabIndex        =   10
         Top             =   6405
         Width           =   1545
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   585
         Left            =   120
         TabIndex        =   6
         Top             =   6300
         Width           =   5955
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1110
            TabIndex        =   5
            Top             =   180
            Width           =   4365
            _ExtentX        =   7699
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Height          =   285
            Left            =   60
            TabIndex        =   8
            Top             =   210
            Width           =   1095
         End
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   5490
            TabIndex        =   7
            Top             =   180
            Width           =   375
         End
      End
      Begin VB.CommandButton cmdPreview 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   375
         Left            =   8250
         TabIndex        =   0
         Top             =   6405
         Width           =   1545
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   9930
         TabIndex        =   1
         Top             =   6405
         Width           =   1545
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   6180
         Top             =   6352
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6015
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   5910
         _ExtentX        =   10425
         _ExtentY        =   10610
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5280
         Left            =   6240
         TabIndex        =   4
         Top             =   960
         Width           =   5235
      End
      Begin VB.Label lblRepName 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   165
         Left            =   6360
         TabIndex        =   9
         Top             =   720
         Width           =   1635
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSMA03"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSMA03"
Private Const TITLE_NAME = "รายงาน"
Private Const SCREEN_ID = "EMSMA03"

' ประเภทการขอซื้อจัดจ้าง
Private Const mAll As String = "A"
Private Const mInORG As String = "Y"
Private Const mOutORg As String = "N"
Private Const mPart As String = "P"

Private mCurrent_Key_Report As String
Private Const FilterPic = "Text (*.txt)|*.txt"

'Report Zone---------------------
Private mVSP As SVSP
Private mReport As Object
Private frmPrev As frmPreview
'--------------------------------

Private FlagSelectRpt As Boolean

Public Event UnloadForm()
Private Enum FraReport
   C_RA01 = 0
   C_RA02_03
   C_RA04_05
   C_RA06
   C_RA07
   C_RA08_09
   C_RA10
   C_RA11_12
   
   C_COUNT
End Enum

Private Enum CtrlReport

   C_RA01_FR = 0 '0
   C_RA01_TO '1
   
   C_RA02_03_FR '2
   C_RA02_03_TO '3
   
   C_RA04_05_FR '4
   C_RA04_05_TO '5
   
   C_RA06_FR '6
   C_RA06_TO '7
   
   C_RA07_FR '8
   C_RA07_TO '9
   
   C_RA08_09_FR '10
   C_RA08_09_TO '11
   
   C_RA10_FR '12
   C_RA10_TO '13

   C_RA11_12_FR '14
   C_RA11_12_TO '15

End Enum

Private Const DATE_CAPTION As String = "วันที่"
Private Const DATE_FR_CAPTION As String = "วันที่ (จาก)"
Private Const DATE_TO_CAPTION As String = "วันที่ (ถึง)"

Private Const MAT_TYPE_CAPTION As String = "รหัสประเภทวัสดุสำนักงาน"
Private Const MAT_TYPE_FR_CAPTION As String = "รหัสประเภทวัสดุสำนักงาน (จาก)"
Private Const MAT_TYPE_TO_CAPTION As String = "รหัสประเภทวัสดุสำนักงาน (ถึง)"

Private Const MAT_CODE_CAPTION As String = "หมายเลขวัสดุสำนักงาน"
Private Const MAT_NAME_CAPTION As String = "ชื่อวัสดุสำนักงาน"
Private Const DOC_STATUS_CAPTION As String = "สถานะ"

Private Const ORG_CODE_CAPTION As String = "รหัสศูนย์เครื่องจักรกล"
Private Const ORG_CODE_FR_CAPTION As String = "รหัสศูนย์เครื่องจักรกล (จาก)"
Private Const ORG_CODE_TO_CAPTION As String = "รหัสศูนย์เครื่องจักรกล (ถึง)"

Private mCOrg_FR As clsOrg
Private mCOrg_TO As clsOrg
Private mClsOM As clsOfficeMat

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHK_TRUE Then
      cmdToFile.Enabled = True
      txtToFile.Enabled = True
      txtToFile.Text = gAppPathReport & mCurrent_Key_Report & ".csv" 'treeReport.SelectedItem.Key & ".txt"
   Else
      cmdToFile.Enabled = False
      txtToFile.Enabled = False
      txtToFile.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOfficeMat_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not OnCmdOfficeMatClick(txtOfficeMatCode(Index), txtOfficeMatName(Index), FLAG_Y, mClsOM) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOfficeMat_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPreView_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim lngErrCode As Long
   
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
'#############  validate report  ################
   If Not Validate_Data_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value And txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, " Paht File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If

'#############  Load Form Preview ################
   Set frmPrev = New frmPreview
   Load frmPrev

   Set mVSP = frmPrev.mSVSP

   If Not Process_Report Then
      GoTo BEFORE_EXIT
   End If
   
   Set mReport.SetVsp = mVSP

'#############  save file ################
   If chkToFile.value Then
      frmPrev.mSVSP.SaveFile = True
      frmPrev.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPrev.mSVSP.OpenSaveFile
   Else
      frmPrev.mSVSP.SaveFile = False
   End If

'############# show report  ################
   If mReport.ShowData(lngErrCode) Then
      If lngErrCode = RET_DATA_NOT_FOUND Or lngErrCode = RET_OK Then
         Call Openform_Child(frmPrev, frmMain.hwnd, True)
      End If
   End If
   
BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not mReport Is Nothing Then Set mReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
   
ErrHandle:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not mReport Is Nothing Then Set mReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim lngErrCode As Long

   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
'#############  validate report  ################

   If Not Validate_Data_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value And txtToFile.Text = "" Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      Call GetResMsg(0, GetMsg(Missing_Data, " Part File"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If

'#############  Load Form Preview ################
   
   Set frmPrev = New frmPreview

   If Not Process_Report Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPrev
   
   Set mVSP = frmPrev.mSVSP
   Set mReport.SetVsp = mVSP

'#############  save file ################

   If chkToFile.value Then
      frmPrev.mSVSP.SaveFile = True
      frmPrev.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPrev.mSVSP.OpenSaveFile
   Else
      frmPrev.mSVSP.SaveFile = False
   End If
   
'#############  Print report  ################

   If mReport.ShowData(lngErrCode) Then
      If lngErrCode = RET_OK Then
         Set frmPrintDialog.vsPrinterObject = frmPrev.mSVSP.VSPrinterObj
         mLock.UnlockUI
         frmPrintDialog.Show vbModal
      End If
   End If

BEFORE_EXIT:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not mReport Is Nothing Then Set mReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI

   Exit Sub
ErrHandle:
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not mReport Is Nothing Then Set mReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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
   mLock.init Me
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCOrg_FR = New clsOrg
   Set mCOrg_TO = New clsOrg
   Set mClsOM = New clsOfficeMat
   
   Me.tag = SCREEN_ID
   
   Call InitForm_Style(Me, True, True)
   Call InitialReportFrame
   Call LoadReport
   Call AddCboItem
      
   FlagSelectRpt = False
   
   txtToFile.Locked = True
   lblRepName.BackColor = &HFFFFFF
   lblReport.Caption = "รายงาน (EMSMA03)"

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

Private Sub LoadReport()
On Error GoTo ErrHandle

   Dim i As Long
   
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, SCREEN_ID, "รายงาน"
   
   With treeReport
   
         '1****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA01", (i + 1) & ". รายงานทะเบียนวัสดุสำนักงาน"
         i = i + 1
         '2****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA02", (i + 1) & ". รายงานบัญชีวัสดุ (พ.2-02)"
         i = i + 1
         '3****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA03", (i + 1) & ". รายงานบัตรคุมพัสดุ (พ.2-03)"
         i = i + 1
         '4****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA04", (i + 1) & ". รายงานรายละเอียดรายการรับ รายการจ่าย และจำนวนคงเหลือของวัสดุสำนักงาน"
         i = i + 1
         '5****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA05", (i + 1) & ". รายงานสรุปจำนวนรายการรับ รายการจ่าย และจำนวนคงเหลือของวัสดุสำนักงาน"
         i = i + 1
         '6****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA06", (i + 1) & ". รายงานสรุปการจัดซื้อจัดจ้างประจำเดือน "
         i = i + 1
         '7****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA07", (i + 1) & ". รายงานสรุปใบเบิกตามช่วงเวลาที่กำหนด "
         i = i + 1
         '8****
         '9****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA08", (i + 1) & ". รายงานสรุปวัสดุสำนักงานประจำงวด "
         i = i + 1
         '10****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA09", (i + 1) & ". บัญชีตรวจสอบวัสดุสำนักงานประจำปี "
         i = i + 1
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA10", (i + 1) & ". รายงานทะเบียนใบสั่งซื้อ "
         i = i + 1
         '11****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA11", (i + 1) & ". บัญชีรายการวัสดุสำนักงานคงเหลือประจำงวด เรียงตามศูนย์เครื่องจักรกล"
         i = i + 1
         '12****
         .Nodes.Add SCREEN_ID, tvwChild, "EMSRA12", (i + 1) & ". บัญชีรายการวัสดุสำนักงานคงเหลือประจำงวด เรียงตามประเภทวัสดุสำนักงาน"
         i = i + 1

      Call SetTreePermission(SCREEN_ID, treeReport)
        
   End With
   
   treeReport.Nodes(1).Expanded = True
   chkToFile.value = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   Err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mClsOM = Nothing

   Set mLock = Nothing
   Set frmEMSMA03 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call TreenReportClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddCboItem()
On Error GoTo ErrHandle

   cboStatus(C_RA01_FR).Clear
   cboStatus(C_RA01_FR).AddItem "ทั้งหมด"
   cboStatus(C_RA01_FR).AddItem "ใช้งาน"
   cboStatus(C_RA01_FR).AddItem "ยกเลิก"
   cboStatus(C_RA01_FR).listindex = 0
   
   cboStatus(C_RA07_FR).Clear
   cboStatus(C_RA07_FR).AddItem "ทั้งหมด"
   cboStatus(C_RA07_FR).AddItem "สร้าง"
   cboStatus(C_RA07_FR).AddItem "อนุมัติ"
   cboStatus(C_RA07_FR).AddItem "ดำเนินการจัดหา"
   cboStatus(C_RA07_FR).AddItem "ปิด"
   cboStatus(C_RA07_FR).AddItem "ยกเลิก"
   cboStatus(C_RA07_FR).listindex = 0
   
   cboPeriod(C_RA02_03_FR).Clear
   cboPeriod(C_RA02_03_FR).AddItem "12"
   cboPeriod(C_RA02_03_FR).AddItem "24"
   cboPeriod(C_RA02_03_FR).listindex = 0
   
   cboPeriod(C_RA08_09_FR).Clear
   cboPeriod(C_RA08_09_FR).AddItem "12"
   cboPeriod(C_RA08_09_FR).AddItem "24"
   cboPeriod(C_RA08_09_FR).listindex = 0

   cboPeriod(C_RA11_12_FR).Clear
   cboPeriod(C_RA11_12_FR).AddItem "12"
   cboPeriod(C_RA11_12_FR).AddItem "24"
   cboPeriod(C_RA11_12_FR).listindex = 0

   cboFlagRequest(C_RA06_FR).Clear
   cboFlagRequest(C_RA06_FR).AddItem "ทั้งหมด"
   cboFlagRequest(C_RA06_FR).AddItem "ซื้อมาจ่ายไป"
   cboFlagRequest(C_RA06_FR).AddItem "ซื้อเข้าคลังพัสดุ"
   cboFlagRequest(C_RA06_FR).listindex = 0
   
   If Not LoadComboBudgetMonth(cboMonth(C_RA06_FR), , True) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCboItem")
   Err.Raise gErrhandler.LastErrNo, "AddCboItem", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty(FraIndex As FraReport, ByRef i As Integer)
On Error GoTo ErrHandle
   
   Select Case FraIndex
      Case C_RA01
      
         Call SetSmartTextBoxProperty(txtMatTypeCode(C_RA01_FR), i, , , gMaxLengthEQTypeCode, Align_Center)
         Call SetCtrlProperty(cmdFindMatType(C_RA01_FR), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA01_FR), i, True)
         
         Call SetSmartTextBoxProperty(txtMatTypeCode(C_RA01_TO), i, , , gMaxLengthEQTypeCode, Align_Center)
         Call SetCtrlProperty(cmdFindMatType(C_RA01_TO), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA01_TO), i, True)
         
         Call SetSmartTextBoxProperty(txtOfficeMatCode(C_RA01_FR), i, , , gMaxLengthDocNo)
         Call SetCtrlProperty(cmdOfficeMat(C_RA01_FR), i)
         Call SetSmartTextBoxProperty(txtMatName(C_RA01_FR), i, , , gMaxLengthName)
         
         Call SetCtrlProperty(cboStatus(C_RA01_FR), i)

      Case C_RA02_03
      
         Call SetSmartTextBoxProperty(txtBudgetYear(C_RA02_03_FR), i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
         Call SetCtrlProperty(cboPeriod(C_RA02_03_FR), i)
         
         Call SetCtrlProperty(mskOrgCode(C_RA02_03_FR), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA02_03_FR), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA02_03_FR), i, True)
         
         Call SetSmartTextBoxProperty(txtMatTypeCode(C_RA02_03_FR), i, , , gMaxLengthEQTypeCode, Align_Center)
         Call SetCtrlProperty(cmdFindMatType(C_RA02_03_FR), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA02_03_FR), i, True)
         
         Call SetSmartTextBoxProperty(txtMatTypeCode(C_RA02_03_TO), i, , , gMaxLengthEQTypeCode, Align_Center)
         Call SetCtrlProperty(cmdFindMatType(C_RA02_03_TO), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA02_03_TO), i, True)
      
         Call SetSmartTextBoxProperty(txtOfficeMatCode(C_RA02_03_FR), i, , , gMaxLengthDocNo)
         Call SetCtrlProperty(cmdOfficeMat(C_RA02_03_FR), i)

      Case C_RA04_05
      
         Call SetCtrlProperty(mskOrgCode(C_RA04_05_FR), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA04_05_FR), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA04_05_FR), i, True)
         
         Call SetCtrlProperty(mskOrgCode(C_RA04_05_TO), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA04_05_TO), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA04_05_TO), i, True)
         
         Call SetSmartTextBoxProperty(txtMatTypeCode(C_RA04_05_FR), i, , , gMaxLengthEQTypeCode, Align_Center)
         Call SetCtrlProperty(cmdFindMatType(C_RA04_05_FR), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA04_05_FR), i, True)
         
         Call SetSmartTextBoxProperty(txtMatTypeCode(C_RA04_05_TO), i, , , gMaxLengthEQTypeCode, Align_Center)
         Call SetCtrlProperty(cmdFindMatType(C_RA04_05_TO), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA04_05_TO), i, True)

         Call SetSmartTextBoxProperty(txtOfficeMatCode(C_RA04_05_FR), i, , , gMaxLengthDocNo)
         Call SetCtrlProperty(cmdOfficeMat(C_RA04_05_FR), i)
         
         Call SetCtrlProperty(mskDate(C_RA04_05_FR), i)
         Call SetCtrlProperty(cmdDate(C_RA04_05_FR), i)
          
         Call SetCtrlProperty(mskDate(C_RA04_05_TO), i)
         Call SetCtrlProperty(cmdDate(C_RA04_05_TO), i)
        
      Case C_RA06
      
         Call SetSmartTextBoxProperty(txtBudgetYear(C_RA06_FR), i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
         Call SetCtrlProperty(cboMonth(C_RA06_FR), i)
         Call SetCtrlProperty(cboFlagRequest(C_RA06_FR), i)
         
         Call SetCtrlProperty(mskOrgCode(C_RA06_FR), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA06_FR), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA06_FR), i, True)
         
         Call SetCtrlProperty(mskOrgCode(C_RA06_TO), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA06_TO), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA06_TO), i, True)

      Case C_RA07
      
         Call SetCtrlProperty(mskOrgCode(C_RA07_FR), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA07_FR), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA07_FR), i, True)
         
         Call SetCtrlProperty(mskOrgCode(C_RA07_TO), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA07_TO), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA07_TO), i, True)
         
         Call SetCtrlProperty(mskDate(C_RA07_FR), i)
         Call SetCtrlProperty(cmdDate(C_RA07_FR), i)
          
         Call SetCtrlProperty(mskDate(C_RA07_TO), i)
         Call SetCtrlProperty(cmdDate(C_RA07_TO), i)
         
         Call SetCtrlProperty(cboStatus(C_RA07_FR), i)
      
      Case C_RA08_09
      
         Call SetSmartTextBoxProperty(txtBudgetYear(C_RA08_09_FR), i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
         Call SetCtrlProperty(cboPeriod(C_RA08_09_FR), i)

         Call SetCtrlProperty(mskOrgCode(C_RA08_09_FR), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA08_09_FR), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA08_09_FR), i, True)

         Call SetSmartTextBoxProperty(txtMatTypeCode(C_RA08_09_FR), i, , , gMaxLengthEQTypeCode, Align_Center)
         Call SetCtrlProperty(cmdFindMatType(C_RA08_09_FR), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA08_09_FR), i, True)
      
      Case C_RA10
         
         Call SetSmartTextBoxProperty(txtBudgetYear(C_RA10_FR), i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
         
         Call SetCtrlProperty(mskOrgCode(C_RA10_FR), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA10_FR), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA10_FR), i, True)
         
         Call SetCtrlProperty(mskOrgCode(C_RA10_TO), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA10_TO), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA10_TO), i, True)
         
         Call SetCtrlProperty(mskDate(C_RA10_FR), i)
         Call SetCtrlProperty(cmdDate(C_RA10_FR), i)
          
         Call SetCtrlProperty(mskDate(C_RA10_TO), i)
         Call SetCtrlProperty(cmdDate(C_RA10_TO), i)

      Case C_RA11_12
         Call SetSmartTextBoxProperty(txtBudgetYear(C_RA11_12_FR), i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
         Call SetCtrlProperty(cboPeriod(C_RA11_12_FR), i)
         
         Call SetCtrlProperty(mskOrgCode(C_RA11_12_FR), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA11_12_FR), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA11_12_FR), i, True)
         
         Call SetCtrlProperty(mskOrgCode(C_RA11_12_TO), i)
         Call SetCtrlProperty(cmdFindOrg(C_RA11_12_TO), i)
         Call SetSmartTextBoxProperty(txtOrgName(C_RA11_12_TO), i, True)
         
         Call SetCtrlProperty(txtMatTypeCode(C_RA11_12_FR), i)
         Call SetCtrlProperty(cmdFindMatType(C_RA11_12_FR), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA11_12_FR), i, True)
         
         Call SetCtrlProperty(txtMatTypeCode(C_RA11_12_TO), i)
         Call SetCtrlProperty(cmdFindMatType(C_RA11_12_TO), i)
         Call SetSmartTextBoxProperty(txtMatTypeName(C_RA11_12_TO), i, True)

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCtrlTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetCtrlTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialReportFrame()
On Error GoTo ErrHandle
Dim i As Integer

   For i = Frame.LBound To Frame.UBound
      Frame(i).top = 1200
      Frame(i).Left = 6340
      Frame(i).Caption = ""
      Frame(i).BorderStyle = 0
      Frame(i).Visible = False
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialReportFrame")
   Err.Raise gErrhandler.LastErrNo, "InitialReportFrame", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition(FrameReport As FraReport)
On Error GoTo ErrHandle

   chkToFile.value = 0
   txtToFile.Text = ""
   txtToFile.Enabled = False
   cmdToFile.Enabled = False

   Select Case FrameReport
      Case C_RA01
         txtMatTypeCode(C_RA01_FR).Text = ""
         txtMatTypeCode(C_RA01_TO).Text = ""
         
         txtOfficeMatCode(C_RA01_FR).Text = ""
         txtOfficeMatCode(C_RA01_FR).id = ""
         txtOfficeMatName(C_RA01_FR).Text = ""
         txtMatName(C_RA01_FR).Text = ""
         
         cboStatus(C_RA01_FR).listindex = 0
   
      Case C_RA02_03
         txtBudgetYear(C_RA02_03_FR).Text = gUser.Default_Budget_Year
         cboPeriod(C_RA02_03_FR).listindex = 0
                  
         mskOrgCode(C_RA02_03_FR).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         mskOrgCode(C_RA02_03_FR).tag = ""
         txtOrgName(C_RA02_03_FR).Text = gUser.Org_Name
         
         If Not gUser.Org_Center = "Y" Then
            mskOrgCode(C_RA02_03_FR).Enabled = False
            cmdFindOrg(C_RA02_03_FR).Enabled = False
         End If

         txtMatTypeCode(C_RA02_03_FR).Text = ""
         txtMatTypeCode(C_RA02_03_FR).tag = ""
         txtMatTypeName(C_RA02_03_FR).Text = ""
         
         txtMatTypeCode(C_RA02_03_TO).Text = ""
         txtMatTypeCode(C_RA02_03_TO).tag = ""
         txtMatTypeName(C_RA02_03_TO).Text = ""
         
         txtOfficeMatCode(C_RA02_03_FR).Text = ""
         txtOfficeMatCode(C_RA02_03_FR).id = ""
         txtOfficeMatName(C_RA02_03_FR).Text = ""

      Case C_RA04_05
      
         mskOrgCode(C_RA04_05_FR).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         mskOrgCode(C_RA04_05_FR).tag = ""
         txtOrgName(C_RA04_05_FR).Text = gUser.Org_Name
         
         If Not gUser.Org_Center = "Y" Then
            mskOrgCode(C_RA04_05_TO).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
            mskOrgCode(C_RA04_05_TO).tag = ""
            txtOrgName(C_RA04_05_TO).Text = gUser.Org_Name
            
            mskOrgCode(C_RA04_05_FR).Enabled = False
            cmdFindOrg(C_RA04_05_FR).Enabled = False
            
            mskOrgCode(C_RA04_05_TO).Enabled = False
            cmdFindOrg(C_RA04_05_TO).Enabled = False
         Else
            mskOrgCode(C_RA04_05_TO).Text = gConstOrgAddressFormat
            mskOrgCode(C_RA04_05_TO).tag = ""
            txtOrgName(C_RA04_05_TO).Text = ""
            
            mskOrgCode(C_RA04_05_FR).Enabled = True
            cmdFindOrg(C_RA04_05_FR).Enabled = True
            
            mskOrgCode(C_RA04_05_TO).Enabled = True
            cmdFindOrg(C_RA04_05_TO).Enabled = True
         End If
         
         txtMatTypeCode(C_RA04_05_FR).Text = ""
         txtMatTypeCode(C_RA04_05_FR).id = ""
         
         txtMatTypeCode(C_RA04_05_TO).Text = ""
         txtMatTypeCode(C_RA04_05_TO).id = ""
         
         txtMatTypeName(C_RA04_05_FR).Text = ""
         txtMatTypeName(C_RA04_05_TO).Text = ""
         
         txtOfficeMatCode(C_RA04_05_FR).Text = ""
         txtOfficeMatCode(C_RA04_05_FR).id = ""
         txtOfficeMatName(C_RA04_05_FR).Text = ""
         
         mskDate(C_RA04_05_FR).Text = gConstMskDate
         mskDate(C_RA04_05_TO).Text = gConstMskDate
         
      Case C_RA06
      
         txtBudgetYear(C_RA06_FR).Text = gUser.Default_Budget_Year
         cboMonth(C_RA06_FR).listindex = -1
         cboFlagRequest(C_RA06_FR).listindex = 0
         
         mskOrgCode(C_RA06_FR).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         mskOrgCode(C_RA06_FR).tag = ""
         txtOrgName(C_RA06_FR).Text = gUser.Org_Name
         
         If Not gUser.Org_Center = "Y" Then
            mskOrgCode(C_RA06_TO).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
            mskOrgCode(C_RA06_TO).tag = ""
            txtOrgName(C_RA06_TO).Text = gUser.Org_Name
            
            mskOrgCode(C_RA06_FR).Enabled = False
            cmdFindOrg(C_RA06_FR).Enabled = False
            
            mskOrgCode(C_RA06_TO).Enabled = False
            cmdFindOrg(C_RA06_TO).Enabled = False
         Else
            mskOrgCode(C_RA06_TO).Text = gConstOrgAddressFormat
            mskOrgCode(C_RA06_TO).tag = ""
            txtOrgName(C_RA06_TO).Text = ""
            
            mskOrgCode(C_RA06_FR).Enabled = True
            cmdFindOrg(C_RA06_FR).Enabled = True
            
            mskOrgCode(C_RA06_TO).Enabled = True
            cmdFindOrg(C_RA06_TO).Enabled = True
         End If

      Case C_RA07
      
         mskOrgCode(C_RA07_FR).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         mskOrgCode(C_RA07_FR).tag = ""
         txtOrgName(C_RA07_FR).Text = gUser.Org_Name
         
         If Not gUser.Org_Center = "Y" Then
            mskOrgCode(C_RA07_TO).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
            mskOrgCode(C_RA07_TO).tag = ""
            txtOrgName(C_RA07_TO).Text = gUser.Org_Name
            
            mskOrgCode(C_RA07_FR).Enabled = False
            cmdFindOrg(C_RA07_FR).Enabled = False
            
            mskOrgCode(C_RA07_TO).Enabled = False
            cmdFindOrg(C_RA07_TO).Enabled = False
         Else
            mskOrgCode(C_RA07_TO).Text = gConstOrgAddressFormat
            mskOrgCode(C_RA07_TO).tag = ""
            txtOrgName(C_RA07_TO).Text = ""
            
            mskOrgCode(C_RA07_FR).Enabled = True
            cmdFindOrg(C_RA07_FR).Enabled = True
            
            mskOrgCode(C_RA07_TO).Enabled = True
            cmdFindOrg(C_RA07_TO).Enabled = True
         End If
      
         mskDate(C_RA07_FR).Text = gConstMskDate
         mskDate(C_RA07_TO).Text = gConstMskDate
         
         cboStatus(C_RA07_FR).listindex = 0
      
      Case C_RA08_09
      
         txtBudgetYear(C_RA08_09_FR).Text = gUser.Default_Budget_Year
         cboPeriod(C_RA08_09_FR).listindex = 0
         
         mskOrgCode(C_RA08_09_FR).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgName(C_RA08_09_FR).Text = gUser.Org_Name

         If Not gUser.Org_Center = "Y" Then
            mskOrgCode(C_RA08_09_FR).Enabled = False
            cmdFindOrg(C_RA08_09_FR).Enabled = False
         End If

         txtMatTypeCode(C_RA08_09_FR).Text = ""
         txtMatTypeCode(C_RA08_09_FR).id = ""
         
         txtMatTypeName(C_RA08_09_FR).Text = ""
      
      Case C_RA10
         
         txtBudgetYear(C_RA10_FR).Text = gUser.Default_Budget_Year
         
         mskOrgCode(C_RA10_FR).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         mskOrgCode(C_RA10_FR).tag = ""
         txtOrgName(C_RA10_FR).Text = gUser.Org_Name
         If Not gUser.Org_Center = "Y" Then
            mskOrgCode(C_RA10_TO).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
            mskOrgCode(C_RA10_TO).tag = ""
            txtOrgName(C_RA10_TO).Text = gUser.Org_Name
            
            mskOrgCode(C_RA10_FR).Enabled = False
            cmdFindOrg(C_RA10_FR).Enabled = False
            
            mskOrgCode(C_RA10_TO).Enabled = False
            cmdFindOrg(C_RA10_TO).Enabled = False
         Else
            mskOrgCode(C_RA10_TO).Text = gConstOrgAddressFormat
            mskOrgCode(C_RA10_TO).tag = ""
            txtOrgName(C_RA10_TO).Text = ""
            
            mskOrgCode(C_RA10_FR).Enabled = True
            cmdFindOrg(C_RA10_FR).Enabled = True
            
            mskOrgCode(C_RA10_TO).Enabled = True
            cmdFindOrg(C_RA10_TO).Enabled = True
         End If
         
         mskDate(C_RA10_FR).Text = gConstMskDate
         mskDate(C_RA10_TO).Text = gConstMskDate
   
      Case C_RA11_12
         txtBudgetYear(C_RA11_12_FR).Text = gUser.Default_Budget_Year
         cboPeriod(C_RA11_12_FR).listindex = 0
         
         mskOrgCode(C_RA11_12_FR).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
         mskOrgCode(C_RA11_12_FR).tag = ""
         txtOrgName(C_RA11_12_FR).Text = gUser.Org_Name
         txtMatTypeName(C_RA11_12_FR).Enabled = False
         txtMatTypeName(C_RA11_12_TO).Enabled = False
         If Not gUser.Org_Center = "Y" Then
            mskOrgCode(C_RA11_12_TO).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
            mskOrgCode(C_RA11_12_TO).tag = ""
            txtOrgName(C_RA11_12_TO).Text = gUser.Org_Name
            
            mskOrgCode(C_RA11_12_FR).Enabled = False
            cmdFindOrg(C_RA11_12_FR).Enabled = False
            txtOrgName(C_RA11_12_FR).Enabled = False
    
            mskOrgCode(C_RA11_12_TO).Enabled = False
            cmdFindOrg(C_RA11_12_TO).Enabled = False
            txtOrgName(C_RA11_12_TO).Enabled = False
         Else
            mskOrgCode(C_RA11_12_TO).Text = gConstOrgAddressFormat
            mskOrgCode(C_RA11_12_TO).tag = ""
            txtOrgName(C_RA11_12_TO).Text = ""
            
            mskOrgCode(C_RA11_12_FR).Enabled = True
            cmdFindOrg(C_RA11_12_FR).Enabled = True
            txtOrgName(C_RA11_12_FR).Enabled = False
            
            mskOrgCode(C_RA11_12_TO).Enabled = True
            cmdFindOrg(C_RA11_12_TO).Enabled = True
            txtOrgName(C_RA11_12_TO).Enabled = False
         End If
         
         
         txtMatTypeCode(C_RA11_12_FR).Text = ""
         txtMatTypeCode(C_RA11_12_FR).tag = ""
         txtMatTypeName(C_RA11_12_FR).Text = ""
         
         txtMatTypeCode(C_RA11_12_TO).Text = ""
         txtMatTypeCode(C_RA11_12_TO).tag = ""
         txtMatTypeName(C_RA11_12_TO).Text = ""

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SelectFrameReport(FrameIndex As FraReport)
On Error GoTo ErrHandle

   InitialReportFrame
   Frame(FrameIndex).Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFrameReport")
   Err.Raise gErrhandler.LastErrNo, "SelectFrameReport", gErrhandler.LastErrMsg
End Sub

Private Sub TreenReportClick()
On Error GoTo ErrHandle
Dim i As Integer
   
   cmdToFile.Enabled = False
   FlagSelectRpt = True
   
   mCurrent_Key_Report = treeReport.SelectedItem.Key
   cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   
   lblReport.Caption = treeReport.SelectedItem.Text & " (" & mCurrent_Key_Report & ")"

   Call SetCtrlProperty(treeReport, i)
   
   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key
   
      Case "EMSRA01"
         Call InitCtrlProperty(C_RA01, i)
         Call ClearCondition(C_RA01)
         SelectFrameReport C_RA01
         
      Case "EMSRA02"
         Call InitCtrlProperty(C_RA02_03, i)
         Call ClearCondition(C_RA02_03)
         SelectFrameReport C_RA02_03
         
      Case "EMSRA03"
         Call InitCtrlProperty(C_RA02_03, i)
         Call ClearCondition(C_RA02_03)
         SelectFrameReport C_RA02_03
         
      Case "EMSRA04"
         Call InitCtrlProperty(C_RA04_05, i)
         Call ClearCondition(C_RA04_05)
         SelectFrameReport C_RA04_05
         
      Case "EMSRA05"
         Call InitCtrlProperty(C_RA04_05, i)
         Call ClearCondition(C_RA04_05)
         SelectFrameReport C_RA04_05
         
      Case "EMSRA06"
         Call InitCtrlProperty(C_RA06, i)
         Call ClearCondition(C_RA06)
         SelectFrameReport C_RA06
         
      Case "EMSRA07"
         Call InitCtrlProperty(C_RA07, i)
         Call ClearCondition(C_RA07)
         SelectFrameReport C_RA07
         
      Case "EMSRA08"
         lblPeriod(C_RA08_09_FR).Visible = True
         cboPeriod(C_RA08_09_FR).Visible = True
         Call InitCtrlProperty(C_RA08_09, i)
         Call ClearCondition(C_RA08_09)
         SelectFrameReport C_RA08_09
         
      Case "EMSRA09"
         lblPeriod(C_RA08_09_FR).Visible = False
         cboPeriod(C_RA08_09_FR).Visible = False
         Call InitCtrlProperty(C_RA08_09, i)
         Call ClearCondition(C_RA08_09)
         SelectFrameReport C_RA08_09
         
      Case "EMSRA10"
         Call InitCtrlProperty(C_RA10, i)
         Call ClearCondition(C_RA10)
         Call SelectFrameReport(C_RA10)

      Case "EMSRA11"
         Call InitCtrlProperty(C_RA11_12, i)
         Call ClearCondition(C_RA11_12)
         SelectFrameReport C_RA11_12
         
      Case "EMSRA12"
         Call InitCtrlProperty(C_RA11_12, i)
         Call ClearCondition(C_RA11_12)
         SelectFrameReport C_RA11_12

      Case Else
         Call InitialReportFrame
      
   End Select
   
   Call SetCtrlProperty(chkToFile, i)
   Call SetCtrlProperty(txtToFile, i)
   Call SetCtrlProperty(cmdToFile, i)
   Call SetCtrlProperty(cmdPrint, i)
   Call SetCtrlProperty(cmdPreview, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data_Preview() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType

Validate_Data_Preview = False

   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key
      Case "EMSRA01"
         If Not txtMatTypeCode(C_RA01_FR).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA01_FR).Text, MAT_TYPE_FR_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA01_FR).Visible And txtMatTypeCode(C_RA01_FR).Enabled Then
                  txtMatTypeCode(C_RA01_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA01_FR), txtMatTypeName(C_RA01_FR)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA01_FR).Visible And txtMatTypeCode(C_RA01_FR).Enabled Then
                  txtMatTypeCode(C_RA01_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If txtMatTypeCode(C_RA01_TO).Text = "" And Not txtMatTypeCode(C_RA01_FR).Text = "" Then
            txtMatTypeCode(C_RA01_TO).Text = txtMatTypeCode(C_RA01_FR).Text
         End If
         
         If Not txtMatTypeCode(C_RA01_TO).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA01_TO).Text, MAT_TYPE_TO_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA01_TO).Visible And txtMatTypeCode(C_RA01_TO).Enabled Then
                  txtMatTypeCode(C_RA01_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA01_TO), txtMatTypeName(C_RA01_TO)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA01_TO).Visible And txtMatTypeCode(C_RA01_TO).Enabled Then
                  txtMatTypeCode(C_RA01_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      
      Case "EMSRA02", "EMSRA03"
         If Not AccValidate_Lengh(txtBudgetYear(C_RA02_03_FR).Text, "ปีงบประมาณ", 4, 4, True, False) Then GoTo BEFORE_EXIT

         If Not AccValidate_BudgetYear(txtBudgetYear(C_RA02_03_FR).Text, , True) Then
            mLock.UnlockUI
            If txtBudgetYear(C_RA02_03_FR).Visible And txtBudgetYear(C_RA02_03_FR).Enabled Then
               txtBudgetYear(C_RA02_03_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If cboPeriod(C_RA02_03_FR).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Require_Data_Combo, "งวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboPeriod(C_RA02_03_FR).Visible = True And cboPeriod(C_RA02_03_FR).Enabled = True Then
               cboPeriod(C_RA02_03_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   
         If mskOrgCode(C_RA02_03_FR).Text = gConstOrgAddressFormat Then
            Call GetResMsg(0, GetMsg(Missing_Data, ORG_CODE_CAPTION), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrgCode(C_RA02_03_FR).Visible And mskOrgCode(C_RA02_03_FR).Enabled Then
               mskOrgCode(C_RA02_03_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            If Not AccValidate_Org_Ex(mskOrgCode(C_RA02_03_FR), txtOrgName(C_RA02_03_FR), ORG_CODE_CAPTION, True) Then
               mLock.UnlockUI
               If mskOrgCode(C_RA02_03_FR).Visible And mskOrgCode(C_RA02_03_FR).Enabled Then
                  mskOrgCode(C_RA02_03_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

         If Not txtMatTypeCode(C_RA02_03_FR).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA02_03_FR).Text, MAT_TYPE_FR_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA02_03_FR).Visible And txtMatTypeCode(C_RA02_03_FR).Enabled Then
                  txtMatTypeCode(C_RA02_03_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA02_03_FR), txtMatTypeName(C_RA02_03_FR)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA02_03_FR).Visible And txtMatTypeCode(C_RA02_03_FR).Enabled Then
                  txtMatTypeCode(C_RA02_03_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If txtMatTypeCode(C_RA02_03_TO).Text = "" And Not txtMatTypeCode(C_RA02_03_FR).Text = "" Then
            txtMatTypeCode(C_RA02_03_TO).Text = txtMatTypeCode(C_RA02_03_FR).Text
         End If
         
         If Not txtMatTypeCode(C_RA02_03_TO).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA02_03_TO).Text, MAT_TYPE_TO_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA02_03_TO).Visible And txtMatTypeCode(C_RA02_03_TO).Enabled Then
                  txtMatTypeCode(C_RA02_03_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA02_03_TO), txtMatTypeName(C_RA02_03_TO)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA02_03_TO).Visible And txtMatTypeCode(C_RA02_03_TO).Enabled Then
                  txtMatTypeCode(C_RA02_03_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

      Case "EMSRA04", "EMSRA05"
         If Not AccValidate_Org_FromTo_Ex(mskOrgCode(C_RA04_05_FR), txtOrgName(C_RA04_05_FR), _
                                          mskOrgCode(C_RA04_05_TO), txtOrgName(C_RA04_05_TO), _
                                          ORG_CODE_FR_CAPTION, ORG_CODE_TO_CAPTION, _
                                          True, False, WhichErr) Then
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  mLock.UnlockUI
                  If mskOrgCode(C_RA04_05_FR).Visible And mskOrgCode(C_RA04_05_FR).Enabled Then
                     mskOrgCode(C_RA04_05_FR).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               Case ERR_TYPE_TO
                  mLock.UnlockUI
                  If mskOrgCode(C_RA04_05_TO).Visible And mskOrgCode(C_RA04_05_TO).Enabled Then
                     mskOrgCode(C_RA04_05_TO).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End Select
         End If
      
         If Not txtMatTypeCode(C_RA04_05_FR).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA08_09_FR).Text, MAT_TYPE_FR_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA04_05_FR).Visible And txtMatTypeCode(C_RA04_05_FR).Enabled Then
                  txtMatTypeCode(C_RA04_05_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA04_05_FR), txtMatTypeName(C_RA04_05_FR)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA04_05_FR).Visible And txtMatTypeCode(C_RA04_05_FR).Enabled Then
                  txtMatTypeCode(C_RA04_05_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If txtMatTypeCode(C_RA04_05_TO).Text = "" And Not txtMatTypeCode(C_RA04_05_FR).Text = "" Then
            txtMatTypeCode(C_RA04_05_TO).Text = txtMatTypeCode(C_RA04_05_FR).Text
         End If
         
         If Not txtMatTypeCode(C_RA04_05_TO).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA08_09_FR).Text, MAT_TYPE_TO_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA04_05_TO).Visible And txtMatTypeCode(C_RA04_05_TO).Enabled Then
                  txtMatTypeCode(C_RA04_05_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA04_05_TO), txtMatTypeName(C_RA04_05_TO)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA04_05_TO).Visible And txtMatTypeCode(C_RA04_05_TO).Enabled Then
                  txtMatTypeCode(C_RA04_05_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Not AccValidate_Date(mskDate(C_RA04_05_FR).Text, DATE_FR_CAPTION, False, True) Then
            mLock.UnlockUI
            If mskDate(C_RA04_05_FR).Visible And mskDate(C_RA04_05_FR).Enabled Then
               mskDate(C_RA04_05_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(C_RA04_05_FR), mskDate(C_RA04_05_TO), _
                                           DATE_FR_CAPTION, DATE_TO_CAPTION, _
                                           , , , WhichErr) Then
            mLock.UnlockUI
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  If mskDate(C_RA04_05_FR).Visible And mskDate(C_RA04_05_FR).Enabled Then
                     mskDate(C_RA04_05_FR).SetFocus
                  End If
               Case ERR_TYPE_TO
               
            End Select
            GoTo BEFORE_EXIT
         End If

      Case "EMSRA06"
         If Not AccValidate_Lengh(txtBudgetYear(C_RA06_FR).Text, "ปีงบประมาณ", 4, 4, True, False) Then GoTo BEFORE_EXIT
         
         If Not AccValidate_BudgetYear(txtBudgetYear(C_RA06_FR).Text, , True) Then
            mLock.UnlockUI
            If txtBudgetYear(C_RA06_FR).Visible And txtBudgetYear(C_RA06_FR).Enabled Then
               txtBudgetYear(C_RA06_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         ' VALIDATE CBOMONTH ??????

         If cboFlagRequest(C_RA06_FR).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Require_Data_Combo, "ประเภทการขอซื้อ/จ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboFlagRequest(C_RA06_FR).Visible = True And cboFlagRequest(C_RA06_FR).Enabled = True Then
               cboFlagRequest(C_RA06_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
         If Not AccValidate_Org_FromTo_Ex(mskOrgCode(C_RA06_FR), txtOrgName(C_RA06_FR), _
                                          mskOrgCode(C_RA06_TO), txtOrgName(C_RA06_TO), _
                                          ORG_CODE_FR_CAPTION, ORG_CODE_TO_CAPTION, _
                                          True, False, WhichErr) Then
            mLock.UnlockUI
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  If mskOrgCode(C_RA06_FR).Visible And mskOrgCode(C_RA06_FR).Enabled Then
                     mskOrgCode(C_RA06_FR).SetFocus
                  End If
               Case ERR_TYPE_TO
                  If mskOrgCode(C_RA06_TO).Visible And mskOrgCode(C_RA06_TO).Enabled Then
                     mskOrgCode(C_RA06_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
      
      Case "EMSRA07"
         If Not AccValidate_Org_FromTo_Ex(mskOrgCode(C_RA07_FR), txtOrgName(C_RA07_FR), _
                                          mskOrgCode(C_RA07_TO), txtOrgName(C_RA07_TO), _
                                          ORG_CODE_FR_CAPTION, ORG_CODE_TO_CAPTION, _
                                          True, False, WhichErr) Then
            mLock.UnlockUI
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  If mskOrgCode(C_RA07_FR).Visible And mskOrgCode(C_RA07_FR).Enabled Then
                     mskOrgCode(C_RA07_FR).SetFocus
                  End If
               Case ERR_TYPE_TO
                  If mskOrgCode(C_RA07_TO).Visible And mskOrgCode(C_RA07_TO).Enabled Then
                     mskOrgCode(C_RA07_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date(mskDate(C_RA07_FR), DATE_FR_CAPTION, False, True) Then
            mLock.UnlockUI
            If mskDate(C_RA07_FR).Visible And mskDate(C_RA07_FR).Enabled Then
               mskDate(C_RA07_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(C_RA07_FR), mskDate(C_RA07_TO), _
                                           DATE_FR_CAPTION, DATE_TO_CAPTION, False, False, _
                                           False, WhichErr) Then
            mLock.UnlockUI
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  If mskDate(C_RA07_FR).Visible And mskDate(C_RA07_FR).Enabled Then
                     mskDate(C_RA07_FR).SetFocus
                  End If
               Case ERR_TYPE_TO
                  If mskDate(C_RA07_TO).Visible And mskDate(C_RA07_TO).Enabled Then
                     mskDate(C_RA07_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If

      Case "EMSRA08", "EMSRA09"
         If Not AccValidate_Lengh(txtBudgetYear(C_RA08_09_FR).Text, "ปีงบประมาณ", 4, 4, True, False) Then GoTo BEFORE_EXIT
         
         If Not AccValidate_BudgetYear(txtBudgetYear(C_RA08_09_FR).Text, , True) Then
            mLock.UnlockUI
            If txtBudgetYear(C_RA08_09_FR).Visible And txtBudgetYear(C_RA08_09_FR).Enabled Then
               txtBudgetYear(C_RA08_09_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mCurrent_Key_Report = "EMSRA08" Then
            If cboPeriod(C_RA08_09_FR).listindex = -1 Then
               Call GetResMsg(0, GetMsg(Require_Data_Combo, "งวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboPeriod(C_RA08_09_FR).Visible And cboPeriod(C_RA08_09_FR).Enabled Then
                  cboPeriod(C_RA08_09_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If mskOrgCode(C_RA08_09_FR).Text = gConstOrgAddressFormat Then
            Call GetResMsg(0, GetMsg(Missing_Data, ORG_CODE_CAPTION), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrgCode(C_RA08_09_FR).Visible And mskOrgCode(C_RA08_09_FR).Enabled Then
               mskOrgCode(C_RA08_09_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         Else
            If Not AccValidate_Org_Ex(mskOrgCode(C_RA08_09_FR), txtOrgName(C_RA08_09_FR), ORG_CODE_CAPTION, True) Then
               mLock.UnlockUI
               If mskOrgCode(C_RA08_09_FR).Visible And mskOrgCode(C_RA08_09_FR).Enabled Then
                  mskOrgCode(C_RA08_09_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Not txtMatTypeCode(C_RA08_09_FR).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA08_09_FR).Text, MAT_TYPE_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA08_09_FR).Visible And txtMatTypeCode(C_RA08_09_FR).Enabled Then
                  txtMatTypeCode(C_RA08_09_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA08_09_FR), txtMatTypeName(C_RA08_09_FR)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA08_09_FR).Visible And txtMatTypeCode(C_RA08_09_FR).Enabled Then
                  txtMatTypeCode(C_RA08_09_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
   
      Case "EMSRA10"
         
         
         
         If Not AccValidate_Lengh(txtBudgetYear(C_RA10_FR).Text, "ปีงบประมาณ", 4, 4, , False) Then GoTo BEFORE_EXIT

         If Not AccValidate_BudgetYear(txtBudgetYear(C_RA10_FR).Text) Then
            mLock.UnlockUI
            If txtBudgetYear(C_RA10_FR).Visible And txtBudgetYear(C_RA10_FR).Enabled Then
               txtBudgetYear(C_RA10_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrgCode(C_RA10_FR), txtOrgName(C_RA10_FR), _
                                          mskOrgCode(C_RA10_TO), txtOrgName(C_RA10_TO), _
                                          ORG_CODE_FR_CAPTION, ORG_CODE_TO_CAPTION, _
                                           , False, WhichErr) Then
            mLock.UnlockUI
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  If mskOrgCode(C_RA10_FR).Visible And mskOrgCode(C_RA10_FR).Enabled Then
                     mskOrgCode(C_RA10_FR).SetFocus
                  End If
               Case ERR_TYPE_TO
                  If mskOrgCode(C_RA10_TO).Visible And mskOrgCode(C_RA10_TO).Enabled Then
                     mskOrgCode(C_RA10_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(C_RA10_FR), mskDate(C_RA10_TO), _
                                           DATE_FR_CAPTION, DATE_TO_CAPTION, False, False, _
                                           False, WhichErr) Then
            mLock.UnlockUI
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  If mskDate(C_RA10_FR).Visible And mskDate(C_RA10_FR).Enabled Then
                     mskDate(C_RA10_FR).SetFocus
                  End If
               Case ERR_TYPE_TO
                  If mskDate(C_RA10_TO).Visible And mskDate(C_RA10_TO).Enabled Then
                     mskDate(C_RA10_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If

      Case "EMSRA11", "EMSRA12"
         If Not txtMatTypeCode(C_RA11_12_FR).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA11_12_FR).Text, MAT_TYPE_FR_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA11_12_FR).Visible And txtMatTypeCode(C_RA11_12_FR).Enabled Then
                  txtMatTypeCode(C_RA11_12_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA11_12_FR), txtMatTypeName(C_RA11_12_FR)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA11_12_FR).Visible And txtMatTypeCode(C_RA11_12_FR).Enabled Then
                  txtMatTypeCode(C_RA11_12_FR).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If txtMatTypeCode(C_RA11_12_TO).Text = "" And Not txtMatTypeCode(C_RA11_12_FR).Text = "" Then
            txtMatTypeCode(C_RA11_12_TO).Text = txtMatTypeCode(C_RA11_12_FR).Text
         End If
         
         If Not txtMatTypeCode(C_RA11_12_TO).Text = "" Then
            If Not AccValidate_Lengh(txtMatTypeCode(C_RA11_12_TO).Text, MAT_TYPE_TO_CAPTION, 2, 2, False, False) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA11_12_TO).Visible And txtMatTypeCode(C_RA11_12_TO).Enabled Then
                  txtMatTypeCode(C_RA11_12_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If Not GetOfficeMatType(txtMatTypeCode(C_RA11_12_TO), txtMatTypeName(C_RA11_12_TO)) Then
               mLock.UnlockUI
               If txtMatTypeCode(C_RA11_12_TO).Visible And txtMatTypeCode(C_RA11_12_TO).Enabled Then
                  txtMatTypeCode(C_RA11_12_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Not AccValidate_Lengh(txtBudgetYear(C_RA11_12_FR).Text, "ปีงบประมาณ", 4, 4, , False) Then GoTo BEFORE_EXIT

         If Not AccValidate_BudgetYear(txtBudgetYear(C_RA11_12_FR).Text) Then
            mLock.UnlockUI
            If txtBudgetYear(C_RA11_12_FR).Visible And txtBudgetYear(C_RA11_12_FR).Enabled Then
               txtBudgetYear(C_RA11_12_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrgCode(C_RA11_12_FR), txtOrgName(C_RA11_12_FR), _
                                          mskOrgCode(C_RA11_12_TO), txtOrgName(C_RA11_12_TO), _
                                          ORG_CODE_FR_CAPTION, ORG_CODE_TO_CAPTION, _
                                           , False, WhichErr) Then
            mLock.UnlockUI
            Select Case WhichErr
               Case ERR_TYPE_FROM
                  If mskOrgCode(C_RA11_12_FR).Visible And mskOrgCode(C_RA11_12_FR).Enabled Then
                     mskOrgCode(C_RA11_12_FR).SetFocus
                  End If
               Case ERR_TYPE_TO
                  If mskOrgCode(C_RA11_12_TO).Visible And mskOrgCode(C_RA11_12_TO).Enabled Then
                     mskOrgCode(C_RA11_12_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
         
         If cboPeriod(C_RA11_12_FR).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Require_Data_Combo, "งวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboPeriod(C_RA11_12_FR).Visible = True And cboPeriod(C_RA11_12_FR).Enabled = True Then
               cboPeriod(C_RA11_12_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

   End Select
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
Validate_Data_Preview = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data_Preview")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data_Preview", gErrhandler.LastErrMsg
End Function

Private Function Process_Rpt_Condition(FrameIndex As FraReport) As String
On Error GoTo ErrHandle
Dim RptCondition As String
Dim sSeperateChar As String

   RptCondition = ""
   sSeperateChar = ""

   Select Case FrameIndex
      Case C_RA01
         If Not Trim$(txtMatTypeCode(C_RA01_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & MAT_TYPE_CAPTION & " " & txtMatTypeCode(C_RA01_FR).Text & _
                                                                     " : " & txtMatTypeName(C_RA01_FR).Text
            sSeperateChar = " "
            If Not Trim$(txtMatTypeCode(C_RA01_TO).Text) = "" Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & txtMatTypeCode(C_RA01_TO).Text & _
                                                             " : " & txtMatTypeName(C_RA01_TO).Text
            End If
            sSeperateChar = ", "
         End If
         
         If Not Trim$(txtOfficeMatCode(C_RA01_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & MAT_CODE_CAPTION & " " & txtOfficeMatCode(C_RA01_FR).Text
            sSeperateChar = ", "
         End If

         If Not Trim$(txtMatName(C_RA01_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & MAT_NAME_CAPTION & " " & txtMatName(C_RA01_FR).Text
            sSeperateChar = ", "
         End If
         
         RptCondition = RptCondition & sSeperateChar & DOC_STATUS_CAPTION & " : " & cboStatus(C_RA01_FR).Text
         
      Case C_RA02_03
      Case C_RA04_05
         If Not mskOrgCode(C_RA04_05_FR).Text = gConstOrgAddressFormat Then
            RptCondition = RptCondition & sSeperateChar & ORG_CODE_FR_CAPTION & " " & mskOrgCode(C_RA04_05_FR).Text & " : " _
                                                                                    & txtOrgName(C_RA04_05_FR).Text
                                                                                    
            sSeperateChar = " "
            If Not mskOrgCode(C_RA04_05_TO).Text = gConstOrgAddressFormat Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskOrgCode(C_RA04_05_TO).Text & " : " _
                                                                                       & txtOrgName(C_RA04_05_TO).Text
                                                                                       
            End If
         sSeperateChar = ", "
         End If
         
         If Not Trim$(txtMatTypeCode(C_RA04_05_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & MAT_TYPE_CAPTION & " " & txtMatTypeCode(C_RA04_05_FR).Text & _
                                                                     " : " & txtMatTypeName(C_RA04_05_FR).Text
            sSeperateChar = " "
            If Not Trim$(txtMatTypeCode(C_RA04_05_TO).Text) = "" Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & txtMatTypeCode(C_RA04_05_TO).Text & _
                                                             " : " & txtMatTypeName(C_RA04_05_TO).Text
            End If
            sSeperateChar = ", "
         End If
         
         If Not Trim$(txtOfficeMatCode(C_RA04_05_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & MAT_CODE_CAPTION & " " & txtOfficeMatCode(C_RA04_05_FR).Text
            sSeperateChar = ", "
         End If
         
         If Not mskDate(C_RA04_05_FR).Text = gConstMskDate Then
            RptCondition = RptCondition & sSeperateChar & DATE_FR_CAPTION & " " & mskDate(C_RA04_05_FR).Text
            
            sSeperateChar = " "
            If Not mskDate(C_RA04_05_TO).Text = gConstMskDate Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskDate(C_RA04_05_TO).Text
               
               sSeperateChar = ", "
            End If
         End If
      
      Case C_RA06
         If Not Trim$(txtBudgetYear(C_RA06_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & "ปีงบประมาณ" & " : " & txtBudgetYear(C_RA06_FR).Text
            sSeperateChar = ", "
         End If
         
         If Not cboMonth(C_RA06_FR).Text = "" Then
            RptCondition = RptCondition & sSeperateChar & "เดือน" & " : " & cboMonth(C_RA06_FR).Text
            sSeperateChar = ", "
         End If
         
         If Not cboFlagRequest(C_RA06_FR).Text = "" Then
            RptCondition = RptCondition & sSeperateChar & "ประเภทการขอซื้อ" & " : " & cboFlagRequest(C_RA06_FR).Text
            sSeperateChar = ", "
         End If
      
         If Not mskOrgCode(C_RA06_FR).Text = gConstOrgAddressFormat Then
            RptCondition = RptCondition & sSeperateChar & ORG_CODE_FR_CAPTION & " " & mskOrgCode(C_RA06_FR).Text & " : " _
                                                                                    & txtOrgName(C_RA06_FR).Text
                                                                                    
            sSeperateChar = " "
            If Not mskOrgCode(C_RA06_TO).Text = gConstOrgAddressFormat Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskOrgCode(C_RA06_TO).Text & " : " _
                                                                         & txtOrgName(C_RA06_TO).Text
                                                                                       
            End If
            sSeperateChar = ", "
         End If
      
      Case C_RA07
         If Not mskOrgCode(C_RA07_FR).Text = gConstOrgAddressFormat Then
            RptCondition = RptCondition & sSeperateChar & ORG_CODE_FR_CAPTION & " " & mskOrgCode(C_RA07_FR).Text & " : " _
                                                                                    & txtOrgName(C_RA07_FR).Text
                                                                                    
            sSeperateChar = " "
            If Not mskOrgCode(C_RA07_TO).Text = gConstOrgAddressFormat Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskOrgCode(C_RA07_TO).Text & " : " _
                                                                         & txtOrgName(C_RA07_TO).Text
                                                                                       
            End If
         sSeperateChar = ", "
         End If
         
         If Not mskDate(C_RA07_FR).Text = gConstMskDate Then
            RptCondition = RptCondition & sSeperateChar & DATE_FR_CAPTION & " " & mskDate(C_RA07_FR).Text
            
            sSeperateChar = " "
            If Not mskDate(C_RA07_TO).Text = gConstMskDate Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskDate(C_RA07_TO).Text
               
               sSeperateChar = ", "
            End If
         End If
         
         RptCondition = RptCondition & sSeperateChar & "สถานะ" & " : " & cboStatus(C_RA07_FR).Text
      
      Case C_RA08_09
      
      Case C_RA10
         If Not Trim$(txtBudgetYear(C_RA10_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & "ปีงบประมาณ" & " : " & txtBudgetYear(C_RA10_FR).Text
            sSeperateChar = ", "
         End If
         
         If Not mskOrgCode(C_RA10_FR).Text = gConstOrgAddressFormat Then
            RptCondition = RptCondition & sSeperateChar & ORG_CODE_FR_CAPTION & " " & mskOrgCode(C_RA10_FR).Text & " : " _
                                                                                    & txtOrgName(C_RA10_FR).Text
                                                                                    
            sSeperateChar = " "
            If Not mskOrgCode(C_RA10_TO).Text = gConstOrgAddressFormat Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskOrgCode(C_RA10_TO).Text & " : " _
                                                                         & txtOrgName(C_RA10_TO).Text
                                                                                       
            End If
         sSeperateChar = ", "
         End If
         
         If Not mskDate(C_RA10_FR).Text = gConstMskDate Then
            RptCondition = RptCondition & sSeperateChar & DATE_FR_CAPTION & " " & mskDate(C_RA10_FR).Text
            
            sSeperateChar = " "
            If Not mskDate(C_RA10_TO).Text = gConstMskDate Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskDate(C_RA10_TO).Text
               
               sSeperateChar = ", "
            End If
         End If

      Case C_RA11_12
         If Not Trim$(txtBudgetYear(C_RA11_12_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & "ปีงบประมาณ" & " : " & txtBudgetYear(C_RA11_12_FR).Text
            sSeperateChar = ", "
         End If
         
         If Not cboPeriod(C_RA11_12_FR).Text = "" Then
            RptCondition = RptCondition & sSeperateChar & "ประจำงวด" & " : " & cboPeriod(C_RA11_12_FR).Text
            sSeperateChar = ", "
         End If
         
         If Not mskOrgCode(C_RA11_12_FR).Text = gConstOrgAddressFormat Then
            RptCondition = RptCondition & sSeperateChar & ORG_CODE_FR_CAPTION & " " & mskOrgCode(C_RA11_12_FR).Text & " : " _
                                                                                    & txtOrgName(C_RA11_12_FR).Text
            sSeperateChar = " "
            If Not mskOrgCode(C_RA11_12_TO).Text = gConstOrgAddressFormat Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & mskOrgCode(C_RA11_12_TO).Text & " : " _
                                                                         & txtOrgName(C_RA11_12_TO).Text
            End If
         sSeperateChar = ", "
         End If

         If Not Trim$(txtMatTypeCode(C_RA11_12_FR).Text) = "" Then
            RptCondition = RptCondition & sSeperateChar & MAT_TYPE_CAPTION & " " & txtMatTypeCode(C_RA11_12_FR).Text & _
                                                                     " : " & txtMatTypeName(C_RA11_12_FR).Text
            sSeperateChar = " "
            If Not Trim$(txtMatTypeCode(C_RA11_12_TO).Text) = "" Then
               RptCondition = RptCondition & sSeperateChar & "ถึง" & " " & txtMatTypeCode(C_RA11_12_TO).Text & _
                                                             " : " & txtMatTypeName(C_RA11_12_TO).Text
            End If
            sSeperateChar = ", "
         End If
         
   End Select
   
   Process_Rpt_Condition = RptCondition

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Process_Rpt_COndition")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Process_Report() As Boolean
On Error GoTo ErrHandle
Dim ReportDocStatus As String
Dim ReportBudgetMonth As String
   Process_Report = False

   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key

      Case "EMSRA01"
         Set mReport = New clsRptEMSRA01
         ReportDocStatus = GetCondition(cboStatus(C_RA01_FR).listindex, 1, 2, "Y", "N")
         
         mReport.P_CONDITION = Process_Rpt_Condition(C_RA01)
         mReport.P_OFFICE_MAT_TYPE_CODE_FR = txtMatTypeCode(C_RA01_FR).Text
         mReport.P_OFFICE_MAT_TYPE_CODE_TO = txtMatTypeCode(C_RA01_TO).Text
         mReport.P_OFFICE_MAT_ID = txtOfficeMatCode(C_RA01_FR).id
         mReport.P_OFFICE_MAT_CODE = txtOfficeMatCode(C_RA01_FR).Text
         mReport.P_OFFICE_MAT_NAME = txtMatName(C_RA01_FR).Text
         mReport.P_STATUS = IIf(ReportDocStatus = "", "A", ReportDocStatus)
      
      Case "EMSRA02", "EMSRA03"
         If mCurrent_Key_Report = "EMSRA02" Then
            Set mReport = New clsRptEMSRA02
         Else
            Set mReport = New clsRptEMSRA03
         End If
         
         mReport.P_ORG_ID = mskOrgCode(C_RA02_03_FR).tag
         mReport.P_BUDGET_YEAR = txtBudgetYear(C_RA02_03_FR).Text
         mReport.P_PAYMENT_PERIOD = cboPeriod(C_RA02_03_FR).Text
         mReport.P_OFFICE_MAT_TYPE_CODE_FR = txtMatTypeCode(C_RA02_03_FR).Text
         mReport.P_OFFICE_MAT_TYPE_CODE_TO = txtMatTypeCode(C_RA02_03_TO).Text
         mReport.P_OFFICE_MAT_ID = txtOfficeMatCode(C_RA02_03_FR).id
         mReport.P_OFFICE_MAT_CODE = txtOfficeMatCode(C_RA02_03_FR).Text
               
      Case "EMSRA04", "EMSRA05"
         If mCurrent_Key_Report = "EMSRA04" Then
            Set mReport = New clsRptEMSRA04
         Else
            Set mReport = New clsRptEMSRA05
         End If
         
         mReport.P_CONDITION = Process_Rpt_Condition(C_RA04_05)
         mReport.P_ORG_CODE_FR = Unformat_Org(mskOrgCode(C_RA04_05_FR).Text)
         mReport.P_ORG_CODE_TO = Unformat_Org(mskOrgCode(C_RA04_05_TO).Text)
         mReport.P_OFFICE_MAT_TYPE_CODE_FR = txtMatTypeCode(C_RA04_05_FR).Text
         mReport.P_OFFICE_MAT_TYPE_CODE_TO = txtMatTypeCode(C_RA04_05_TO).Text
         mReport.P_OFFICE_MAT_ID = txtOfficeMatCode(C_RA04_05_FR).id
         mReport.P_OFFICE_MAT_CODE = txtOfficeMatCode(C_RA04_05_FR).Text
         mReport.P_REC_DATE_FR = DateDMY2YMD(mskDate(C_RA04_05_FR).Text)
         mReport.P_REC_DATE_TO = DateDMY2YMD(mskDate(C_RA04_05_TO).Text)

      Case "EMSRA06"
         Set mReport = New clsRptEMSRA06
         Call GetIndexOfCboBudgetMonth(cboMonth(C_RA06_FR), ReportBudgetMonth)
         
         mReport.P_BUDGET_YEAR = txtBudgetYear(C_RA06_FR).Text
         mReport.P_BUDGET_MONTH = ReportBudgetMonth
         mReport.P_CONDITION = Process_Rpt_Condition(C_RA06)
         mReport.P_ORG_CODE_FR = Unformat_Org(mskOrgCode(C_RA06_FR).Text)
         mReport.P_ORG_CODE_TO = Unformat_Org(mskOrgCode(C_RA06_TO).Text)

         ReportDocStatus = "A"
         
         Select Case cboFlagRequest(C_RA06_FR).listindex
            Case 1
               ReportDocStatus = "1"
            Case 2
               ReportDocStatus = "2"
         End Select
         
         mReport.P_FLAG_REQUEST = ReportDocStatus
     
      Case "EMSRA07"
         Set mReport = New clsRptEMSRA07

         mReport.P_CONDITION = Process_Rpt_Condition(C_RA07)
         mReport.P_ORG_CODE_FR = Unformat_Org(mskOrgCode(C_RA07_FR).Text)
         mReport.P_ORG_CODE_TO = Unformat_Org(mskOrgCode(C_RA07_TO).Text)
         mReport.P_REC_DATE_FR = DateDMY2YMD(mskDate(C_RA07_FR).Text)
         mReport.P_REC_DATE_TO = DateDMY2YMD(mskDate(C_RA07_TO).Text)

         Select Case cboStatus(C_RA07_FR).listindex
            Case 0
               ReportDocStatus = "L"
            Case 1
               ReportDocStatus = F102_STATUS_OPEN
            Case 2
               ReportDocStatus = F102_STATUS_APPROVE
            Case 3
               ReportDocStatus = F102_STATUS_PROCUMENT
            Case 4
               ReportDocStatus = F102_STATUS_CLOSE
            Case 5
               ReportDocStatus = F102_STATUS_CANCEL
         End Select

         mReport.P_STATUS = ReportDocStatus
      
      Case "EMSRA08"
         Set mReport = New clsRptEMSRA08
         
         mReport.P_ORG_ID = gUser.ORG_ID
         mReport.P_REPORT_ORG_ID = mskOrgCode(C_RA08_09_FR).tag
         mReport.P_BUDGET_YEAR = txtBudgetYear(C_RA08_09_FR).Text
         mReport.P_PAYMENT_PERIOD = cboPeriod(C_RA08_09_FR).Text
         mReport.P_ORG_NAME = txtOrgName(C_RA08_09_FR).Text
         mReport.P_OFFICE_MAT_TYPE_ID = txtMatTypeCode(C_RA08_09_FR).id
   
      Case "EMSRA09"
         Set mReport = New clsRptEMSRA09
         
         mReport.P_ORG_ID = gUser.ORG_ID
         mReport.P_BUDGET_YEAR = txtBudgetYear(C_RA08_09_FR).Text
         mReport.P_REPORT_ORG_ID = mskOrgCode(C_RA08_09_FR).tag
         mReport.P_OFFICE_MAT_TYPE_ID = txtMatTypeCode(C_RA08_09_FR).id

      Case "EMSRA10"
         Set mReport = New clsRptEMSRA10

         mReport.P_CONDITION = Process_Rpt_Condition(C_RA10)
         mReport.P_BUDGET_YEAR = txtBudgetYear(C_RA10_FR).Text
         mReport.P_ORG_CODE_FR = Unformat_Org(mskOrgCode(C_RA10_FR).Text)
         mReport.P_ORG_CODE_TO = Unformat_Org(mskOrgCode(C_RA10_TO).Text)
         mReport.P_F128_DATE_FR = DateDMY2YMD(mskDate(C_RA10_FR).Text)
         mReport.P_F128_DATE_TO = DateDMY2YMD(mskDate(C_RA10_TO).Text)
         mReport.CHK_FULL = chkFull.value

      Case "EMSRA11"
         Set mReport = New clsRptEMSRA11

         mReport.P_CONDITION = Process_Rpt_Condition(C_RA11_12)
         mReport.P_BUDGET_YEAR = txtBudgetYear(C_RA11_12_FR).Text
         mReport.P_PAYMENT_PERIOD = cboPeriod(C_RA11_12_FR).Text
         mReport.P_ORG_CODE_FR = Unformat_Org(mskOrgCode(C_RA11_12_FR).Text)
         mReport.P_ORG_CODE_TO = Unformat_Org(mskOrgCode(C_RA11_12_TO).Text)
         mReport.P_OFFICE_MAT_TYPE_CODE_FR = txtMatTypeCode(C_RA11_12_FR).Text
         mReport.P_OFFICE_MAT_TYPE_CODE_TO = txtMatTypeCode(C_RA11_12_TO).Text
         
      Case "EMSRA12"
         Set mReport = New clsRptEMSRA12

         mReport.P_CONDITION = Process_Rpt_Condition(C_RA11_12)
         mReport.P_BUDGET_YEAR = txtBudgetYear(C_RA11_12_FR).Text
         mReport.P_PAYMENT_PERIOD = cboPeriod(C_RA11_12_FR).Text
         mReport.P_ORG_CODE_FR = Unformat_Org(mskOrgCode(C_RA11_12_FR).Text)
         mReport.P_ORG_CODE_TO = Unformat_Org(mskOrgCode(C_RA11_12_TO).Text)
         mReport.P_OFFICE_MAT_TYPE_CODE_FR = txtMatTypeCode(C_RA11_12_FR).Text
         mReport.P_OFFICE_MAT_TYPE_CODE_TO = txtMatTypeCode(C_RA11_12_TO).Text

   End Select
   
   Process_Report = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Process_Report")
   Err.Raise gErrhandler.LastErrNo, "Process_Report", gErrhandler.LastErrMsg
End Function

Private Sub treeReport_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call TreenReportClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'---- CONTROL EVENT

Private Sub txtMatTypeCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtMatTypeCode(Index).id = ""
   txtMatTypeName(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatTypeCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT

   If txtMatTypeCode(Index).Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสประเภทวัสดุสำนักงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo FOCUS_MAT_TYPE
   End If
   
   If Not AccValidate_Lengh(txtMatTypeCode(Index).Text, "รหัสประเภทวัสดุสำนักงาน", 2, 2, False, False) Then
      GoTo FOCUS_MAT_TYPE
   End If

   If Not GetOfficeMatType(txtMatTypeCode(Index), txtMatTypeName(Index)) Then
      GoTo FOCUS_MAT_TYPE
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
FOCUS_MAT_TYPE:
   mLock.UnlockUI
   If txtMatTypeCode(Index).Visible And txtMatTypeCode(Index).Enabled Then
      txtMatTypeCode(Index).SetFocus
   End If
   GoTo BEFORE_EXIT
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindMatType_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not OnClickMatType(txtMatTypeCode(Index), txtMatTypeName(Index)) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindMatType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle

   mskOrgCode(Index).tag = ""
   txtOrgName(Index).Text = ""
   
   Select Case Index
      Case C_RA01_FR, C_RA02_03_FR, C_RA04_05_FR, C_RA06_FR, C_RA07_FR, C_RA08_09_FR, C_RA10_FR, C_RA11_12_FR
         Set mCOrg_FR = New clsOrg
      Case C_RA01_TO, C_RA02_03_TO, C_RA04_05_TO, C_RA06_TO, C_RA07_TO, C_RA08_09_TO, C_RA10_TO, C_RA11_12_TO
         Set mCOrg_TO = New clsOrg
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
Dim sCOrg As clsOrg
Set sCOrg = New clsOrg

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If mskOrgCode(Index).Text = gConstOrgAddressFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo FOCUS_ORG_CODE
   End If
   
      Select Case Index
      Case C_RA01_FR, C_RA02_03_FR, C_RA04_05_FR, C_RA06_FR, C_RA07_FR, C_RA08_09_FR, C_RA10_FR, C_RA11_12_FR
         If Not GetOrg_Acc(mCOrg_FR, mskOrgCode(Index)) Then
            GoTo FOCUS_ORG_CODE
         End If
         txtOrgName(Index).Text = mCOrg_FR.Org_Name
         
      Case C_RA01_TO, C_RA02_03_TO, C_RA04_05_TO, C_RA06_TO, C_RA07_TO, C_RA08_09_TO, C_RA10_TO, C_RA11_12_TO
         If Not GetOrg_Acc(mCOrg_TO, mskOrgCode(Index)) Then
            GoTo FOCUS_ORG_CODE
         End If
         txtOrgName(Index).Text = mCOrg_TO.Org_Name
         
   End Select
   
   GoTo FOCUS_ORG_CODE
   
BEFORE_EXIT:
   Set sCOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
FOCUS_ORG_CODE:
   mLock.UnlockUI
   If mskOrgCode(Index).Visible And mskOrgCode(Index).Enabled Then
      mskOrgCode(Index).SetFocus
   End If
   GoTo BEFORE_EXIT
ErrHandle:
   Set sCOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode(Index), txtOrgName(Index)) Then GoTo BEFORE_EXIT
   
   If mskOrgCode(Index).Visible And mskOrgCode(Index).Enabled Then
      mskOrgCode(Index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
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
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If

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

Private Sub txtOfficeMatCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOfficeMatName(Index).Text = ""
   txtOfficeMatCode(Index).id = ""
   
   Set mClsOM = New clsOfficeMat

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtOfficeMatCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatCode(Index).Text, lblOfficeMat(Index).Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtOfficeMatCode(Index).Enabled And txtOfficeMatCode(Index).Visible Then
         txtOfficeMatCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOfficeMat(txtOfficeMatCode(Index), txtOfficeMatName(Index), mClsOM) Then
      mLock.UnlockUI
      If txtOfficeMatCode(Index).Enabled And txtOfficeMatCode(Index).Visible Then
         txtOfficeMatCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOfficeMatCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
