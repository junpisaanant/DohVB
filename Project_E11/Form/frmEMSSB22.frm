VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSSB22 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7305
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7305
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7035
      Left            =   30
      TabIndex        =   44
      Top             =   30
      Width           =   11655
      Begin VB.Frame franame 
         BackColor       =   &H00FFFFFF&
         Height          =   735
         Left            =   6210
         TabIndex        =   77
         Top             =   120
         Width           =   5355
         Begin VB.Label lblReport 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00DD5500&
            Height          =   525
            Left            =   30
            TabIndex        =   78
            Top             =   150
            Width           =   5595
         End
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   380
         Left            =   6270
         TabIndex        =   36
         Top             =   6480
         Width           =   1530
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   585
         Left            =   180
         TabIndex        =   55
         Top             =   6300
         Width           =   5955
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1110
            TabIndex        =   34
            Top             =   180
            Width           =   4365
            _ExtentX        =   7699
            _ExtentY        =   556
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
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Enabled         =   0   'False
            Height          =   285
            Left            =   60
            TabIndex        =   33
            Top             =   210
            Width           =   1095
         End
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   5490
            TabIndex        =   35
            Top             =   180
            Width           =   375
         End
      End
      Begin VB.CommandButton cmdPreView 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   380
         Left            =   8130
         TabIndex        =   37
         Top             =   6480
         Width           =   1560
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   380
         Left            =   9975
         TabIndex        =   38
         Top             =   6480
         Width           =   1530
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6195
         Left            =   180
         TabIndex        =   0
         Top             =   240
         Width           =   5910
         _ExtentX        =   10425
         _ExtentY        =   10927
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
         Height          =   5340
         Left            =   6210
         TabIndex        =   45
         Top             =   945
         Width           =   5355
         Begin VB.Frame fraR1103 
            BackColor       =   &H00C0FFC0&
            Caption         =   "R03"
            Height          =   3100
            Left            =   90
            TabIndex        =   49
            Top             =   1200
            Visible         =   0   'False
            Width           =   5145
            Begin MSMask.MaskEdBox mskOrg 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "###-##"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1054
                  SubFormatType   =   0
               EndProperty
               Height          =   315
               Index           =   3
               Left            =   1170
               TabIndex        =   22
               Top             =   2475
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.CommandButton cmdOrg 
               Caption         =   "..."
               Height          =   315
               Index           =   3
               Left            =   1890
               TabIndex        =   23
               Top             =   2480
               Width           =   375
            End
            Begin EMS.SmartTextBox txtSupplierCode 
               Height          =   315
               Index           =   1
               Left            =   1170
               TabIndex        =   18
               Top             =   1725
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtSupplierName 
               Height          =   315
               Index           =   1
               Left            =   2280
               TabIndex        =   74
               TabStop         =   0   'False
               Top             =   1725
               Width           =   2715
               _ExtentX        =   4789
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin VB.CommandButton cmdSupplier 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   1890
               TabIndex        =   19
               Top             =   1730
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   3
               Left            =   2280
               TabIndex        =   72
               TabStop         =   0   'False
               Top             =   2475
               Width           =   2715
               _ExtentX        =   4789
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   2
               Left            =   2280
               TabIndex        =   71
               TabStop         =   0   'False
               Top             =   2100
               Width           =   2715
               _ExtentX        =   4789
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin MSMask.MaskEdBox mskOrg 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "###-##"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1054
                  SubFormatType   =   0
               EndProperty
               Height          =   315
               Index           =   2
               Left            =   1170
               TabIndex        =   20
               Top             =   2100
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.CommandButton cmdOrg 
               Caption         =   "..."
               Height          =   315
               Index           =   2
               Left            =   1890
               TabIndex        =   21
               Top             =   2100
               Width           =   375
            End
            Begin EMS.SmartTextBox txtSupplierCode 
               Height          =   315
               Index           =   0
               Left            =   1170
               TabIndex        =   16
               Top             =   1350
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtF128No 
               Height          =   315
               Left            =   1170
               TabIndex        =   15
               Top             =   990
               Width           =   2505
               _ExtentX        =   4419
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   1
               Left            =   1170
               TabIndex        =   10
               Top             =   270
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               Alignment       =   2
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
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   2
               Left            =   2220
               Style           =   1  'Graphical
               TabIndex        =   12
               Top             =   640
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   4035
               Style           =   1  'Graphical
               TabIndex        =   14
               Top             =   640
               Width           =   375
            End
            Begin VB.CommandButton cmdSupplier 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   1890
               TabIndex        =   17
               Top             =   1350
               Width           =   375
            End
            Begin EMS.SmartTextBox txtSupplierName 
               Height          =   315
               Index           =   0
               Left            =   2280
               TabIndex        =   50
               TabStop         =   0   'False
               Top             =   1350
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   2
               Left            =   1170
               TabIndex        =   11
               Top             =   645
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
               Index           =   3
               Left            =   2970
               TabIndex        =   13
               Top             =   645
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblSupplierCode 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   900
               TabIndex        =   73
               Top             =   1800
               Width           =   180
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   900
               TabIndex        =   70
               Top             =   2535
               Width           =   180
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสศูนย์ฯ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   255
               TabIndex        =   69
               Top             =   2145
               Width           =   840
            End
            Begin VB.Label lblDocNo 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ใบสั่งซื้อเลขที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   180
               TabIndex        =   64
               Top             =   1050
               Width           =   915
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตั้งแต่วันที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   315
               TabIndex        =   54
               Top             =   690
               Width           =   780
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2700
               TabIndex        =   53
               Top             =   690
               Width           =   180
            End
            Begin VB.Label lblyear2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   120
               TabIndex        =   52
               Top             =   300
               Width           =   975
            End
            Begin VB.Label lblSupplierCode 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้จำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   420
               TabIndex        =   51
               Top             =   1410
               Width           =   675
            End
         End
         Begin VB.Frame fraR1104 
            BackColor       =   &H00C0C0FF&
            Caption         =   "R04, R05"
            Height          =   1995
            Left            =   90
            TabIndex        =   57
            Top             =   3240
            Visible         =   0   'False
            Width           =   5145
            Begin EMS.SmartTextBox txtSupplierName 
               Height          =   315
               Index           =   3
               Left            =   2190
               TabIndex        =   76
               TabStop         =   0   'False
               Top             =   1430
               Width           =   2715
               _ExtentX        =   4789
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin VB.CommandButton cmdSupplier 
               Caption         =   "..."
               Height          =   315
               Index           =   3
               Left            =   1800
               TabIndex        =   32
               Top             =   1430
               Width           =   375
            End
            Begin EMS.SmartTextBox txtSupplierCode 
               Height          =   315
               Index           =   2
               Left            =   1050
               TabIndex        =   29
               Top             =   1050
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.CommandButton cmdSupplier 
               Caption         =   "..."
               Height          =   315
               Index           =   2
               Left            =   1800
               TabIndex        =   30
               Top             =   1050
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   2100
               Style           =   1  'Graphical
               TabIndex        =   26
               Top             =   690
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   5
               Left            =   3915
               Style           =   1  'Graphical
               TabIndex        =   28
               Top             =   690
               Width           =   375
            End
            Begin EMS.SmartTextBox txtF109No 
               Height          =   315
               Left            =   1050
               TabIndex        =   24
               Top             =   330
               Width           =   2505
               _ExtentX        =   4419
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
            Begin EMS.SmartTextBox txtSupplierName 
               Height          =   315
               Index           =   2
               Left            =   2190
               TabIndex        =   58
               TabStop         =   0   'False
               Top             =   1050
               Width           =   2715
               _ExtentX        =   4789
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   4
               Left            =   1050
               TabIndex        =   25
               Top             =   690
               Width           =   1035
               _ExtentX        =   1826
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
               Index           =   5
               Left            =   2850
               TabIndex        =   27
               Top             =   690
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtSupplierCode 
               Height          =   315
               Index           =   3
               Left            =   1050
               TabIndex        =   31
               Top             =   1430
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.Label lblSupplierCode 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   720
               TabIndex        =   75
               Top             =   1500
               Width           =   180
            End
            Begin VB.Label lblSupplierCode 
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้จำหน่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   300
               TabIndex        =   62
               Top             =   1110
               Width           =   675
            End
            Begin VB.Label lblDoc_no 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่สัญญา"
               Height          =   195
               Left            =   180
               TabIndex        =   61
               Top             =   390
               Width           =   795
            End
            Begin VB.Label lblDate 
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               Height          =   195
               Index           =   1
               Left            =   2580
               TabIndex        =   60
               Top             =   750
               Width           =   195
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สัญญา"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   225
               TabIndex        =   59
               Top             =   750
               Width           =   750
            End
         End
         Begin VB.Frame fraR1101 
            BackColor       =   &H00C0E0FF&
            Caption         =   "R01, R02"
            Height          =   1905
            Left            =   90
            TabIndex        =   46
            Top             =   270
            Visible         =   0   'False
            Width           =   5145
            Begin VB.CommandButton cmdOrg 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   1865
               TabIndex        =   7
               Top             =   1010
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   1
               Left            =   2245
               TabIndex        =   68
               TabStop         =   0   'False
               Top             =   1380
               Width           =   2715
               _ExtentX        =   4789
               _ExtentY        =   556
               BackColor       =   14737632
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
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   0
               Left            =   2245
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   1010
               Width           =   2715
               _ExtentX        =   4789
               _ExtentY        =   556
               BackColor       =   14737632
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
               Height          =   315
               Index           =   1
               Left            =   1865
               TabIndex        =   9
               Top             =   1380
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   1
               Left            =   3900
               Style           =   1  'Graphical
               TabIndex        =   5
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   0
               Left            =   2160
               Style           =   1  'Graphical
               TabIndex        =   3
               Top             =   660
               Width           =   375
            End
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   0
               Left            =   1110
               TabIndex        =   1
               Top             =   300
               Width           =   705
               _ExtentX        =   1244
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   0
               Left            =   1110
               TabIndex        =   2
               Top             =   660
               Width           =   1035
               _ExtentX        =   1826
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
               Index           =   1
               Left            =   2820
               TabIndex        =   4
               Top             =   660
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskOrg 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "###-##"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1054
                  SubFormatType   =   0
               EndProperty
               Height          =   315
               Index           =   0
               Left            =   1110
               TabIndex        =   6
               Top             =   1010
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskOrg 
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "###-##"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1054
                  SubFormatType   =   0
               EndProperty
               Height          =   315
               Index           =   1
               Left            =   1110
               TabIndex        =   8
               Top             =   1380
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   1
               Left            =   840
               TabIndex        =   66
               Top             =   1400
               Width           =   180
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสศูนย์ฯ"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   0
               Left            =   175
               TabIndex        =   65
               Top             =   1050
               Width           =   840
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   7
               Left            =   2340
               TabIndex        =   63
               Top             =   720
               Width           =   435
            End
            Begin VB.Label lblyear1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   60
               TabIndex        =   48
               Top             =   360
               Width           =   975
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   6
               Left            =   600
               TabIndex        =   47
               Top             =   720
               Width           =   435
            End
         End
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   5670
         Top             =   6390
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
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
         Height          =   285
         Left            =   6345
         TabIndex        =   56
         Top             =   810
         Visible         =   0   'False
         Width           =   1635
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   39
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   43
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   42
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   41
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   40
         Top             =   0
         Width           =   1000
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSB22"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSB22"
Private Const FORM_TITLE = "รายงาน"
Private Const SCREEN_ID = "EMSSB22"
Private mSCREEN_NO As String

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"

Private rpt  As clsReport

Private ReportCode As String
Private partTypeDesc As String
Private partTypeCode As String
Private blnPartTypeS As Boolean
Private FlagSelectRpt As Boolean

Private mORG_ID(8) As String
Private mCurrent_Key_Report As String
Private mErrCode As Long

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   cmdToFile.Enabled = CBool(chkToFile.value)
   txtToFile.Locked = Not CBool(chkToFile.value)
   txtToFile.Text = IIf(CBool(chkToFile.value), gAppPathReport & mCurrent_Key_Report & ".csv", "")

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

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   txtToFile.Text = cmdDialog.FileName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call Me.Hide
   Call Unload(Me)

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

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrg(Index), txtOrgDesc(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Debug.Print "cmdPrint_Click", treeReport.SelectedItem.Text
   If Not FlagSelectRpt Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         mLock.UnlockUI
         If txtToFile.Visible And txtToFile.Enabled Then
            txtToFile.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
''#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
''############# show report  ################
   Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frmPrintDialog.Show vbModal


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

Private Function ProcessReport() As Boolean
On Error GoTo ErrHandle

   Dim sBudgetYear As String
   Dim sDateFrom As String
   Dim sDateTo As String
   Dim reportName As String
   
   Dim cls As Object
   Dim pSuccess As Boolean
   Dim sOrgTask As String
   
   reportName = IIf(blnPartTypeS, "", "ซื้อ") & partTypeDesc
   
   ProcessReport = False
   
   Select Case mCurrent_Key_Report
      Case ReportCode & "01"
         Set rpt = New clsRptEMSR01
         Call rpt.AddParam(mCurrent_Key_Report, "SCREEN_ID")
         Call rpt.AddParam(txtBudgetYear(0).Text, "BUDGET_YEAR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(0).Text), "DATE_FR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(1).Text), "DATE_TO")
         Call rpt.AddParam(Unformat_Org(mskOrg(0).Text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(1).Text), "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgDesc(0).Text, "ORG_NAME_FR")
         Call rpt.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         Call rpt.AddParam(IIf(blnPartTypeS, "E", "B"), "SERVICE_OPTION")
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(gCurrAppPartType, "PART_TYPE")
         Call rpt.AddParam(reportName, "PART_TYPE_DESC")

      '====================================================================================
      Case ReportCode & "02"
         Set rpt = New clsRptEMSR02
         Call rpt.AddParam(mCurrent_Key_Report, "SCREEN_ID")
         Call rpt.AddParam(txtBudgetYear(0).Text, "BUDGET_YEAR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(0).Text), "DATE_FR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(1).Text), "DATE_TO")
         Call rpt.AddParam(Unformat_Org(mskOrg(0).Text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(1).Text), "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgDesc(0).Text, "ORG_NAME_FR")
         Call rpt.AddParam(txtOrgDesc(1).Text, "ORG_NAME_TO")
         Call rpt.AddParam(IIf(blnPartTypeS, "E", "B"), "SERVICE_OPTION")
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(gCurrAppPartType, "PART_TYPE")
         Call rpt.AddParam(reportName, "PART_TYPE_DESC")

      '====================================================================================
      Case ReportCode & "03"
         Set rpt = New clsRptEMSR03
         Call rpt.AddParam(mCurrent_Key_Report, "SCREEN_ID")
         Call rpt.AddParam(txtBudgetYear(1).Text, "BUDGET_YEAR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(2).Text), "DATE_FR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(3).Text), "DATE_TO")
         Call rpt.AddParam(Unformat_Org(mskOrg(2).Text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(3).Text), "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgDesc(2).Text, "ORG_NAME_FR")
         Call rpt.AddParam(txtOrgDesc(3).Text, "ORG_NAME_TO")
         Call rpt.AddParam(txtSupplierCode(0).Text, "SUPPLIER_CODE_FR")
         Call rpt.AddParam(txtSupplierCode(1).Text, "SUPPLIER_CODE_TO")
         Call rpt.AddParam(txtSupplierName(0).Text, "SUPPLIER_NAME_FR")
         Call rpt.AddParam(txtSupplierName(1).Text, "SUPPLIER_NAME_TO")
         Call rpt.AddParam(txtF128No.Text, "F128_NO")
         Call rpt.AddParam(IIf(blnPartTypeS, "E", "B"), "SERVICE_OPTION")
         Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
         Call rpt.AddParam(gCurrAppPartType, "PART_TYPE")
         Call rpt.AddParam(reportName, "PART_TYPE_DESC")
         
      '====================================================================================
      Case "EMSRB04", "EMSRC04"
         Set rpt = New clsRptEMSR04
         Call rpt.AddParam(mCurrent_Key_Report, "SCREEN_ID")
         Call rpt.AddParam(DateDMY2YMD(mskDate(4).Text), "DATE_FR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(5).Text), "DATE_TO")
         Call rpt.AddParam(txtSupplierCode(2).Text, "SUPPLIER_CODE_FR")
         Call rpt.AddParam(txtSupplierCode(3).Text, "SUPPLIER_CODE_TO")
         Call rpt.AddParam(txtSupplierName(2).Text, "SUPPLIER_NAME_FR")
         Call rpt.AddParam(txtSupplierName(3).Text, "SUPPLIER_NAME_TO")
         Call rpt.AddParam(txtF109No.Text, "F109_NO")
         Call rpt.AddParam(gCurrAppPartType, "PART_TYPE")
         Call rpt.AddParam(partTypeDesc, "PART_TYPE_DESC")

      '====================================================================================
      Case "EMSRB05", "EMSRC05"
         Set rpt = New clsRptEMSR05
         Call rpt.AddParam(mCurrent_Key_Report, "SCREEN_ID")
         Call rpt.AddParam(DateDMY2YMD(mskDate(4).Text), "DATE_FR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(5).Text), "DATE_TO")
         Call rpt.AddParam(txtSupplierCode(2).Text, "SUPPLIER_CODE_FR")
         Call rpt.AddParam(txtSupplierCode(3).Text, "SUPPLIER_CODE_TO")
         Call rpt.AddParam(txtSupplierName(2).Text, "SUPPLIER_NAME_FR")
         Call rpt.AddParam(txtSupplierName(3).Text, "SUPPLIER_NAME_TO")
         Call rpt.AddParam(txtF109No.Text, "F109_NO")
         Call rpt.AddParam(gCurrAppPartType, "PART_TYPE")
         Call rpt.AddParam(partTypeDesc, "PART_TYPE_DESC")
   End Select
   
   ProcessReport = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(txtToFile.Text) Then
         mLock.UnlockUI
         If txtToFile.Visible And txtToFile.Enabled Then
            txtToFile.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
''#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      If mErrCode <> RET_OK Then
         GoTo BEFORE_EXIT
      End If
   End If
''############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreview_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateData_Preview() As Boolean
On Error GoTo ErrHandle

   Dim clsOrg As clsOrg
   Dim cls As clsRenter
   Set cls = New clsRenter
   Dim eERR As Enum_ErrorType
   Dim strMyFr As String
   Dim strMyTo As String
   Dim mm As String
   
   ValidateData_Preview = False
   
   Select Case mCurrent_Key_Report
      Case ReportCode & "01", ReportCode & "02"
         '==== ปีงบประมาณ ===='
         If Not AccValidate_BudgetYear(txtBudgetYear(0).Text, , True) Then
            mLock.UnlockUI
            If txtBudgetYear(0).Visible And txtBudgetYear(0).Enabled Then
               txtBudgetYear(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         '==== วันที่ ===='
         If Not AccValidate_Date_InBudgetYear(mskDate(0).Text, txtBudgetYear(0).Text, "วันที่ (จาก)") Then
            mLock.UnlockUI
            If mskDate(0).Visible And mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_InBudgetYear(mskDate(1).Text, txtBudgetYear(0).Text, "วันที่ (ถึง)") Then
            mLock.UnlockUI
            If mskDate(1).Visible And mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ (จาก)", "วันที่ (ถึง)", False, False, False, eERR) Then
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
         
         '==== รหัสศูนย์ ===='
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(0), txtOrgDesc(0), mskOrg(1), txtOrgDesc(1), "รหัสศูนย์ฯ (จาก)", "รหัสศูนย์ฯ(ถึง)", False, False, eERR) Then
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
         
         If mskOrg(0).Text <> gConstOrgFormat Then
            If Len(mORG_ID(0)) = 0 Then
               Set clsOrg = New clsOrg
         
               If Not GetOrg_Acc(clsOrg, mskOrg(0)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_FROM
                  GoTo BEFORE_EXIT
               End If
         
               mskOrg(0).Text = clsOrg.ORG_FULLCODE
               txtOrgDesc(0).Text = clsOrg.org_name
               mORG_ID(0) = clsOrg.org_id
            End If
         End If
         
         If mskOrg(1).Text <> gConstOrgFormat Then
            If Len(mORG_ID(1)) = 0 Then
               Set clsOrg = New clsOrg
            
               If Not GetOrg_Acc(clsOrg, mskOrg(1)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_TO
                  GoTo BEFORE_EXIT
               End If
         
               mskOrg(1).Text = clsOrg.ORG_FULLCODE
               txtOrgDesc(1).Text = clsOrg.org_name
               mORG_ID(1) = clsOrg.org_id
            End If
         Else
            If mskOrg(0).Text <> gConstOrgFormat Then
               mskOrg(1).Text = mskOrg(0).Text
               txtOrgDesc(1).Text = txtOrgDesc(0).Text
               mORG_ID(1) = mORG_ID(0)
            End If
         End If
         
         If Not ProcessReport Then
            GoTo BEFORE_EXIT
         End If
         
      '====================================================================================
   
      Case ReportCode & "03"
         '==== วันที่ ===='
    
         If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่ (จาก)", "วันที่ (ถึง)", False, False, False, eERR) Then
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
    
         If txtBudgetYear(1).Text <> "" And mskDate(2).Text <> "" Then
            If Not AccValidate_Date_InBudgetYear(mskDate(2).Text, txtBudgetYear(1).Text, "วันที่ (จาก)") Then
               mLock.UnlockUI
               If mskDate(2).Visible And mskDate(2).Enabled Then
                  mskDate(2).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
    
            If Not AccValidate_Date_InBudgetYear(mskDate(3).Text, txtBudgetYear(1).Text, "วันที่ (ถึง)") Then
                mLock.UnlockUI
                If mskDate(3).Visible And mskDate(3).Enabled Then
                         mskDate(3).SetFocus
                      End If
                GoTo BEFORE_EXIT
            End If
         End If
    
         '==== ใบสั่งซื้อ ===='
         
         '==== ผู้จำหน่าย ===='
    
         If Not AccValidate_String_FromTo(txtSupplierCode(0).Text, txtSupplierCode(1).Text, "ผู้จำหน่าย(จาก)", "ผู้จำหน่าย(ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtSupplierCode(0).Visible And txtSupplierCode(0).Enabled Then
                  txtSupplierCode(0).SetFocus
               End If
            Else
               If txtSupplierCode(1).Visible And txtSupplierCode(1).Enabled Then
                  txtSupplierCode(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
   
         If txtSupplierCode(0).Text <> "" Then
            If Len(txtSupplierCode(0).id) = 0 Then
               If Not AccValidate_Lengh(txtSupplierCode(0).Text, "ผู้จำหน่าย(จาก)", 4, 4, False) Then
                  mLock.UnlockUI
                  If txtSupplierCode(0).Enabled And txtSupplierCode(0).Visible Then
                     txtSupplierCode(0).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
          
               If Not GetSupplier(gUser.org_id, txtSupplierCode(0), txtSupplierName(0)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_FROM
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
   
         If txtSupplierCode(1).Text <> "" Then
            If Len(txtSupplierCode(1).id) = 0 Then
               If Not AccValidate_Lengh(txtSupplierCode(1).Text, "ผู้จำหน่าย(ถึง)", 4, 4, False) Then
                  mLock.UnlockUI
                   If txtSupplierCode(1).Enabled And txtSupplierCode(1).Visible Then
                      txtSupplierCode(1).SetFocus
                   End If
                   GoTo BEFORE_EXIT
               End If
                 
               If Not GetSupplier(gUser.org_id, txtSupplierCode(1), txtSupplierName(1)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_FROM
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            If txtSupplierCode(0).Text <> "" Then
               txtSupplierCode(1).Text = txtSupplierCode(0).Text
               txtSupplierName(1).Text = txtSupplierName(0).Text
               txtSupplierCode(1).id = txtSupplierCode(0).id
            End If
         End If
         
         '==== รหัสศูนย์ ===='

         If Not AccValidate_Org_FromTo_Ex(mskOrg(2), txtOrgDesc(2), mskOrg(3), txtOrgDesc(3), "รหัสศูนย์ฯ (จาก)", "รหัสศูนย์ฯ(ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(2).Visible And mskOrg(2).Enabled Then
                  mskOrg(2).SetFocus
               End If
            Else
               If mskOrg(3).Visible And mskOrg(3).Enabled Then
                  mskOrg(3).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
   
         If mskOrg(2).Text <> gConstOrgFormat Then
            If Len(mORG_ID(2)) = 0 Then
               Set clsOrg = New clsOrg
               
               If Not GetOrg_Acc(clsOrg, mskOrg(2)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_FROM
                  GoTo BEFORE_EXIT
               End If
               
               mskOrg(2).Text = clsOrg.ORG_FULLCODE
               txtOrgDesc(2).Text = clsOrg.org_name
               mORG_ID(2) = clsOrg.org_id
            End If
         End If
   
         If mskOrg(3).Text <> gConstOrgFormat Then
            If Len(mORG_ID(3)) = 0 Then
               Set clsOrg = New clsOrg
               
               If Not GetOrg_Acc(clsOrg, mskOrg(3)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_TO
                  GoTo BEFORE_EXIT
               End If
               
               mskOrg(3).Text = clsOrg.ORG_FULLCODE
               txtOrgDesc(3).Text = clsOrg.org_name
               mORG_ID(3) = clsOrg.org_id
            End If
         Else
            If mskOrg(2).Text <> gConstOrgFormat Then
               mskOrg(3).Text = mskOrg(2).Text
               txtOrgDesc(3).Text = txtOrgDesc(2).Text
               mORG_ID(3) = mORG_ID(2)
            End If
         End If

         If Not ProcessReport Then
            GoTo BEFORE_EXIT
         End If
      '====================================================================================
   
      Case "EMSRB04", "EMSRC04", "EMSRB05", "EMSRC05"
   
         '==== เลขที่สัญญา ===='
         '==== วันที่ ===='
         If Not AccValidate_Date_FromTo_Ex(mskDate(4), mskDate(5), "วันที่สัญญา (จาก)", "วันที่สัญญา (ถึง)", False, False, False, eERR) Then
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
    
         '==== ผู้จำหน่าย ===='
 
         If Not AccValidate_String_FromTo(txtSupplierCode(2).Text, txtSupplierCode(3).Text, "ผู้จำหน่าย(จาก)", "ผู้จำหน่าย(ถึง)", False, False, eERR) Then
             mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtSupplierCode(2).Visible And txtSupplierCode(2).Enabled Then
                  txtSupplierCode(2).SetFocus
               End If
            Else
               If txtSupplierCode(3).Visible And txtSupplierCode(3).Enabled Then
                  txtSupplierCode(3).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If

         If txtSupplierCode(2).Text <> "" Then
            If Len(txtSupplierCode(2).id) = 0 Then
               If Not AccValidate_Lengh(txtSupplierCode(2).Text, "ผู้จำหน่าย(จาก)", 4, 4, False) Then
                  mLock.UnlockUI
                  If txtSupplierCode(2).Enabled And txtSupplierCode(2).Visible Then
                     txtSupplierCode(2).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
            
               If Not GetSupplier(gUser.org_id, txtSupplierCode(2), txtSupplierName(2)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_FROM
                  GoTo BEFORE_EXIT
               End If
            End If
         End If
   
         If txtSupplierCode(3).Text <> "" Then
            If Len(txtSupplierCode(3).id) = 0 Then
               If Not AccValidate_Lengh(txtSupplierCode(3).Text, "ผู้จำหน่าย(ถึง)", 4, 4, False) Then
                  mLock.UnlockUI
                  If txtSupplierCode(3).Enabled And txtSupplierCode(3).Visible Then
                     txtSupplierCode(3).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
                     
               
               If Not GetSupplier(gUser.org_id, txtSupplierCode(3), txtSupplierName(3)) Then
                  eERR = Enum_ErrorType.ERR_TYPE_FROM
                  GoTo BEFORE_EXIT
               End If
            End If
         Else
            If txtSupplierCode(2).Text <> "" Then
               txtSupplierCode(3).Text = txtSupplierCode(2).Text
               txtSupplierName(3).Text = txtSupplierName(2).Text
               txtSupplierCode(3).id = txtSupplierCode(2).id
            End If
         End If
          
         If Not ProcessReport Then
            GoTo BEFORE_EXIT
         End If
    
   End Select

   ValidateData_Preview = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Preview")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Preview", gErrhandler.LastErrMsg
End Function


Private Sub cmdSupplier_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call OnCmdSupplierClick(gUser.org_id, txtSupplierCode(Index), txtSupplierName(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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

   Call InitForm_Style(Me, True, True)
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   Call SetHideFra
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E
         partTypeDesc = "เครื่องจักรกล"
         partTypeCode = gAppType.App_E11_Code
         
      Case gAppType.App_Part_Type_P
         partTypeDesc = "ครุภัณฑ์สำนักงาน"
         partTypeCode = gAppType.App_E12_Code
         
      Case gAppType.App_Part_Type_S
         partTypeDesc = "จ้าง"
         partTypeCode = "E"
         blnPartTypeS = True
         lblDocNo.Caption = "ใบสั่งจ้างเลขที่"
         lblSupplierCode.Item(0).Caption = "ผู้รับจ้าง"
   End Select
   
   ReportCode = "EMSR" & partTypeCode
   
   Call InitForm_Style(Me, True, True)
   
   Call LoadReport
      
   FlagSelectRpt = False
   Frame2.Visible = False
   cmdPreView.Visible = False
   cmdPrint.Visible = False
   txtToFile.Locked = True
   
   lblRepName.BackColor = &HFFFFFF
   
   For i = 0 To cmdDate.count - 1
         cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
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
   Dim reportName As String
   Dim reportNameEx As String
   
   reportName = IIf(blnPartTypeS, "", "ซื้อ") & partTypeDesc
   reportNameEx = IIf(blnPartTypeS, "", "ซื้อขาย") & partTypeDesc
   
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, mSCREEN_NO, "รายงาน"
   
   With treeReport
   
      '1****
      .Nodes.Add mSCREEN_NO, tvwChild, "EMSR" & partTypeCode & "01", (i + 1) & ". รายงานสรุปการจัด" & reportName
      i = i + 1
      '2****
      .Nodes.Add mSCREEN_NO, tvwChild, "EMSR" & partTypeCode & "02", (i + 1) & ". รายงานสรุปวงเงินจัด" & reportName & "ที่ดำเนินการแล้ว"
      i = i + 1
      '3****
      .Nodes.Add mSCREEN_NO, tvwChild, "EMSR" & partTypeCode & "03", (i + 1) & ". รายงานทะเบียนใบสั่ง" & reportName
      i = i + 1
      
      If Not blnPartTypeS Then
         '4****
         .Nodes.Add mSCREEN_NO, tvwChild, "EMSR" & partTypeCode & "04", (i + 1) & ". รายงานรายละเอียดงวดการจ่ายเงินค่า" & reportName
         i = i + 1
         '5****
         .Nodes.Add mSCREEN_NO, tvwChild, "EMSR" & partTypeCode & "05", (i + 1) & ". รายงานสรุปสัญญา" & reportNameEx
         i = i + 1
      End If
      
      Call SetTreePermission(mSCREEN_NO, treeReport)
         
   End With
   treeReport.Nodes(1).Expanded = True
   chkToFile.value = 0
'   cmdPrint.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   Err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call Me.Hide
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   If mskDate(Index).Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskDate(Index))
   End If
   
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

   txtOrgDesc(Index).Text = ""
   mORG_ID(Index) = ""
   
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
   Err.Raise gErrhandler.LastErrNo, "MskOrg_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrg(Index)) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg(Index).Text = clsOrg.ORG_FULLCODE
   txtOrgDesc(Index).Text = clsOrg.org_name
   mORG_ID(Index) = clsOrg.org_id
   
BEFORE_EXIT:
   Set clsOrg = Nothing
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

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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

Private Sub TreenReportClick()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   cmdToFile.Enabled = False
   Frame2.Visible = False
   fraR1104.Visible = False
   cmdPreView.Visible = True
   cmdPrint.Visible = True
   FlagSelectRpt = True
   
   Call SetHideFra
   Call ClearField
   
   mCurrent_Key_Report = treeReport.SelectedItem.Key
   fraR1101.Visible = False
   
   cmdPreView.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   
   lblReport.Caption = treeReport.SelectedItem.Text & Space(1) & "(" & mCurrent_Key_Report & ")"
   
   Call SetCtrlProperty(treeReport, i)
   
   If mCurrent_Key_Report <> "EMSS607" Then
      lblRepName.Caption = "(" & mCurrent_Key_Report & ")"
   Else
      lblRepName.Caption = ""
   End If
   
   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key
      Case ReportCode & "01"
         Frame2.Visible = True
         fraR1103.Visible = False
         fraR1104.Visible = False
         fraR1101.Visible = True
         
         fraR1101.Top = 240
         fraR1101.Left = 90
         fraR1101.Height = 1905
         fraR1101.Width = 5145
         fraR1101.BackColor = &HC0FFFF
         fraR1101.Caption = ""
                  
         txtBudgetYear(0).Text = gUser.Default_Budget_Year
         'txtBudgetYear(0).SetFocus
         mskDate(0).Text = gConstMskDate
         mskDate(1).Text = gConstMskDate
         mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgDesc(0).Text = gUser.org_name
         mORG_ID(0) = gUser.org_id
         
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
'         txtToFile.Text = ""
         mLock.UnlockUI

      Case ReportCode & "02"
         Frame2.Visible = True
         fraR1103.Visible = False
         fraR1104.Visible = False
         chkToFile.Enabled = True
         fraR1101.Visible = True
         
         fraR1101.Top = 240
         fraR1101.Left = 90
         fraR1101.Height = 1905
         fraR1101.Width = 5145
         fraR1101.BackColor = &HC0FFFF
         fraR1101.Caption = ""
                 
         mskDate(0).Text = gConstMskDate
         mskDate(1).Text = gConstMskDate
         mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgDesc(0).Text = gUser.org_name
         mORG_ID(0) = gUser.org_id
         
         txtBudgetYear(0).Text = gUser.Default_Budget_Year
         'txtBudgetYear(0).SetFocus
         
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
'         txtToFile.Text = ""
         mLock.UnlockUI
         
      Case ReportCode & "03"
         Frame2.Visible = True
         fraR1101.Visible = False
         fraR1104.Visible = False
         chkToFile.Enabled = True
         fraR1103.Visible = True
         fraR1103.Top = 240
         fraR1103.Left = 90
         fraR1103.Height = 3100
         fraR1103.Width = 5145
         fraR1103.BackColor = &HC0FFFF
         fraR1103.Caption = ""
         mskDate(2).Text = gConstMskDate
         mskDate(3).Text = gConstMskDate
         txtBudgetYear(1).Text = gUser.Default_Budget_Year
         'txtBudgetYear(1).SetFocus
         mskOrg(2).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgDesc(2).Text = gUser.org_name
         mORG_ID(2) = gUser.org_id
         
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
'         txtToFile.Text = ""
         mLock.UnlockUI
         
      Case "EMSRB04", "EMSRC04"
         Frame2.Visible = True
         fraR1101.Visible = False
         fraR1103.Visible = False
         chkToFile.Enabled = True
         fraR1104.Visible = True
         fraR1104.Top = 240
         fraR1104.Left = 90
         fraR1104.Height = 1995
         fraR1104.Width = 5145
         fraR1104.BackColor = &HC0FFFF
         fraR1104.Caption = ""
         txtF109No.Text = ""
         mskDate(4).Text = gConstMskDate
         mskDate(5).Text = gConstMskDate
                 
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
'         txtToFile.Text = ""
         mLock.UnlockUI
         'txtF109No.SetFocus
         
      Case "EMSRB05", "EMSRC05"
         Frame2.Visible = True
         fraR1101.Visible = False
         fraR1103.Visible = False
         chkToFile.Enabled = True
         fraR1104.Visible = True
         fraR1104.Top = 240
         fraR1104.Left = 90
         fraR1104.Height = 1995
         fraR1104.Width = 5145
         fraR1104.BackColor = &HC0FFFF
         fraR1104.Caption = ""
    
         txtF109No.Text = ""
         mskDate(4).Text = gConstMskDate
         mskDate(5).Text = gConstMskDate
         'txtBudgetYear(2).Text = gUser.Default_Budget_Year
                 
         chkToFile.Enabled = True
         chkToFile.value = CHK_FALSE
         txtToFile.Text = ""
         mLock.UnlockUI
         'txtF109No.SetFocus
      
   End Select
   
   Call SetCtrlProperty(chkToFile, i)
   Call SetCtrlProperty(txtToFile, i)
   Call SetCtrlProperty(cmdToFile, i)
   Call SetCtrlProperty(cmdPrint, i)
   Call SetCtrlProperty(cmdPreView, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub

Private Sub treeReport_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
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

Private Function ClearField()
On Error GoTo ErrHandle
   Dim ctl As control
   
   For Each ctl In Me.Controls
      If TypeOf ctl Is SmartTextBox Then
         ctl.Text = ""
      End If
      If TypeOf ctl Is ComboBox Then
         ctl.listindex = -1
      End If
      If TypeOf ctl Is MaskEdBox Then
         ctl.Text = ClearMskEd(ctl)
      End If
      
   Next ctl
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function

Private Sub txtBudgetYear_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtBudgetYear(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSupplierName(Index).Text = ""
   txtSupplierName(Index).id = ""
   txtSupplierCode(Index).id = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtSupplierCode(Index).Text, lblSupplierCode(Index).Caption, 4, 4, False, True) Then
      mLock.UnlockUI
      If txtSupplierCode(Index).Enabled And txtSupplierCode(Index).Visible Then
         txtSupplierCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

    If Not GetSupplier(gUser.org_id, txtSupplierCode(Index), txtSupplierName(Index)) Then GoTo BEFORE_EXIT
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetHideFra()
   On Error GoTo ErrHandle
   Dim i As Integer
   
   Frame2.Visible = False
   franame.Visible = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHideFra")
   Err.Raise gErrhandler.LastErrNo, "SetHideFra", gErrhandler.LastErrMsg
End Sub
