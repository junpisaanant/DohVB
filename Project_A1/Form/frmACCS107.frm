VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS107 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form2"
   ClientHeight    =   7785
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12375
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   ScaleHeight     =   7785
   ScaleWidth      =   12375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   5550
      TabIndex        =   87
      Top             =   6740
      Width           =   2025
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   25
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2740
      TabIndex        =   23
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   24
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1360
      TabIndex        =   22
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   21
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   29
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraReqType 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   360
         Left            =   9210
         TabIndex        =   84
         Top             =   1750
         Width           =   2415
         Begin VB.OptionButton optReqType2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จ่ายผ่านฯ"
            Height          =   255
            Left            =   1200
            TabIndex        =   86
            Top             =   60
            Width           =   1100
         End
         Begin VB.OptionButton optReqType1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จ่ายตรงฯ"
            Height          =   255
            Left            =   120
            TabIndex        =   85
            Top             =   60
            Width           =   975
         End
      End
      Begin EMS.ComboSelect cboName 
         Height          =   315
         Left            =   7260
         TabIndex        =   74
         Top             =   1380
         Width           =   4365
         _ExtentX        =   7699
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
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Left            =   6060
         Style           =   1  'Graphical
         TabIndex        =   71
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTotalDiffAmt 
         Height          =   315
         Left            =   9960
         TabIndex        =   61
         TabStop         =   0   'False
         Top             =   3945
         Width           =   1680
         _ExtentX        =   2963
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
      Begin EMS.SmartTextBox txtTotalPayAmt 
         Height          =   315
         Left            =   8250
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   3945
         Width           =   1680
         _ExtentX        =   2963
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
      Begin EMS.SmartTextBox txtTotalReserveAmt 
         Height          =   315
         Left            =   6540
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   3945
         Width           =   1680
         _ExtentX        =   2963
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
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   2610
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   600
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDebitDate 
         Height          =   315
         Left            =   1410
         TabIndex        =   4
         Top             =   600
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRefDocNo 
         Height          =   315
         Left            =   1410
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   990
         Width           =   1875
         _ExtentX        =   3307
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
      Begin VB.CommandButton cmdFindRefDocNo 
         Caption         =   "..."
         Height          =   315
         Left            =   3330
         TabIndex        =   9
         Top             =   990
         Width           =   375
      End
      Begin VB.OptionButton optF128 
         BackColor       =   &H00FFFFFF&
         Caption         =   "พ.1-28"
         Height          =   285
         Left            =   6075
         TabIndex        =   45
         Top             =   615
         Width           =   825
      End
      Begin VB.OptionButton optPV 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสำคัญจ่าย"
         Height          =   285
         Left            =   4875
         TabIndex        =   6
         Top             =   615
         Value           =   -1  'True
         Width           =   1455
      End
      Begin VB.CommandButton cmdFindOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   4650
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   225
         Width           =   375
      End
      Begin VB.CommandButton cmdNewF128 
         Caption         =   "สร้าง พ.1-28"
         Height          =   315
         Left            =   10245
         TabIndex        =   7
         Top             =   600
         Width           =   1335
      End
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         Left            =   1410
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   225
         Width           =   1215
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   34
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   35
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
            TabIndex        =   36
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
            TabIndex        =   37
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
            TabIndex        =   38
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   42
            Top             =   90
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   41
            Top             =   90
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   40
            Top             =   90
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   39
            Top             =   90
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1710
         Left            =   120
         TabIndex        =   13
         Top             =   2160
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   3016
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         RowHeight       =   19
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS107.frx":0000
         FormatStyle(2)  =   "frmACCS107.frx":015C
         FormatStyle(3)  =   "frmACCS107.frx":020C
         FormatStyle(4)  =   "frmACCS107.frx":02C0
         FormatStyle(5)  =   "frmACCS107.frx":0398
         FormatStyle(6)  =   "frmACCS107.frx":0450
         FormatStyle(7)  =   "frmACCS107.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS107.frx":0550
      End
      Begin EMS.SmartTextBox txtDocAmt 
         Height          =   315
         Left            =   4875
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   990
         Width           =   1575
         _ExtentX        =   2778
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   5070
         TabIndex        =   3
         Top             =   225
         Width           =   6510
         _ExtentX        =   11483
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   3900
         TabIndex        =   1
         Top             =   225
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1410
         TabIndex        =   12
         Top             =   1770
         Width           =   6195
         _ExtentX        =   10927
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   2025
         Left            =   120
         TabIndex        =   30
         Top             =   4230
         Width           =   11535
         Begin VB.CommandButton cmdSrhAccCode 
            Caption         =   "..."
            Height          =   315
            Left            =   3180
            TabIndex        =   15
            Top             =   180
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRemainAmtBF 
            Height          =   315
            Left            =   2430
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   900
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.SmartTextBox txtPayAmt 
            Height          =   315
            Left            =   5880
            TabIndex        =   16
            Top             =   1260
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Left            =   2430
            TabIndex        =   14
            Top             =   180
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Left            =   3600
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   180
            Width           =   5400
            _ExtentX        =   9525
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
         Begin EMS.SmartTextBox txtReserveAmt 
            Height          =   315
            Left            =   2430
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   1260
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.SmartTextBox txtDiffAmt 
            Height          =   315
            Left            =   8220
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   1260
            Width           =   1695
            _ExtentX        =   2990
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
         Begin EMS.SmartTextBox txtRemainAmt 
            Height          =   315
            Left            =   2430
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   1620
            Width           =   1695
            _ExtentX        =   2990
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
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   17
            Top             =   210
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   19
            Top             =   600
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   20
            Top             =   990
            Visible         =   0   'False
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtExpenseName 
            Height          =   315
            Left            =   2430
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   540
            Width           =   3285
            _ExtentX        =   5794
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
         Begin EMS.SmartTextBox txtExpBudgetType 
            Height          =   315
            Left            =   7185
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   540
            Width           =   1815
            _ExtentX        =   3201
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
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   18
            Top             =   585
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   28
            Top             =   990
            Visible         =   0   'False
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtRemainReserveAmt 
            Height          =   315
            Left            =   5880
            TabIndex        =   77
            Top             =   900
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label lblExpPayPeriodRemainAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินค้างจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4515
            TabIndex        =   78
            Top             =   960
            Width           =   1290
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายการค่าใช้จ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1170
            TabIndex        =   66
            Top             =   600
            Width           =   1185
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5820
            TabIndex        =   65
            Top             =   600
            Width           =   1320
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบประมาณคงเหลือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   60
            Top             =   1680
            Width           =   1305
         End
         Begin VB.Label lblDiffAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผลต่าง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7695
            TabIndex        =   58
            Top             =   1320
            Width           =   450
         End
         Begin VB.Label lblReserveAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่กันงบไว้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   54
            Top             =   1320
            Width           =   1455
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1725
            TabIndex        =   50
            Top             =   210
            Width           =   630
         End
         Begin VB.Label lblPayAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่จ่ายจริง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4410
            TabIndex        =   33
            Top             =   1320
            Width           =   1395
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบประมาณคงเหลือก่อนจ่ายจริง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   210
            TabIndex        =   32
            Top             =   960
            Width           =   2145
         End
      End
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   8100
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   600
         Visible         =   0   'False
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   4875
         TabIndex        =   72
         Top             =   1380
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtInvNo 
         Height          =   315
         Left            =   1410
         TabIndex        =   73
         Top             =   1380
         Width           =   2295
         _ExtentX        =   4048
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
      Begin EMS.SmartTextBox txtPayPeriodNo 
         Height          =   315
         Left            =   3900
         TabIndex        =   75
         Top             =   600
         Width           =   720
         _ExtentX        =   1270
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
      Begin EMS.SmartTextBox txtPayTypePAmt 
         Height          =   315
         Left            =   8100
         TabIndex        =   79
         TabStop         =   0   'False
         Top             =   990
         Width           =   1575
         _ExtentX        =   2778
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
      Begin EMS.SmartTextBox txtFineAmt 
         Height          =   315
         Left            =   10245
         TabIndex        =   81
         Top             =   990
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin VB.Label lblReqType 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการเบิกจ่าย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7680
         TabIndex        =   83
         Top             =   1830
         Width           =   1455
      End
      Begin VB.Label lblFineAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าปรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9705
         TabIndex        =   82
         Top             =   990
         Width           =   480
      End
      Begin VB.Label lblPayTypePAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินค้างจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6705
         TabIndex        =   80
         Top             =   990
         Width           =   1290
      End
      Begin VB.Label lblPayPeriodNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "งวดที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3345
         TabIndex        =   76
         Top             =   630
         Width           =   435
      End
      Begin VB.Label lblInvDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ใบแจ้งหนี้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3765
         TabIndex        =   70
         Top             =   1440
         Width           =   1020
      End
      Begin VB.Label lblName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6675
         TabIndex        =   69
         Top             =   1380
         Width           =   480
      End
      Begin VB.Label lblInvNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบแจ้งหนี้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   68
         Top             =   1440
         Width           =   1065
      End
      Begin VB.Label lblCompounded 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   285
         Left            =   150
         TabIndex        =   67
         Top             =   3930
         Width           =   4995
      End
      Begin VB.Label lblF101No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-01"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7170
         TabIndex        =   62
         Top             =   630
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblDetail 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   660
         TabIndex        =   53
         Top             =   1830
         Width           =   675
      End
      Begin VB.Label lblTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวม"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5730
         TabIndex        =   52
         Top             =   3990
         Width           =   735
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3120
         TabIndex        =   48
         Top             =   285
         Width           =   690
      End
      Begin VB.Label lblDocType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบสำคัญจ่าย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   105
         TabIndex        =   47
         Top             =   990
         Width           =   1230
      End
      Begin VB.Label lblAmount 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4020
         TabIndex        =   46
         Top             =   990
         Width           =   765
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่หักเงิน"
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
         Left            =   540
         TabIndex        =   44
         Top             =   600
         Width           =   795
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   465
         TabIndex        =   43
         Top             =   285
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   27
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   26
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS107"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS107"
Private Const SCREEN_ID = gA1_FORM_DEBIT_MONEY_CODE
Private Const TITLE_NAME = "หักเงินงบประมาณ"

Public Event UnloadForm()

Private Enum GACC
   C_ACC_ID = 0
   C_ACC_CODE
   C_ACC_NAME
   C_AVAILABLE_BALANCE
   C_EXP_NAME
   C_BUDGET_TYPE
   C_EXP_ID
   C_EXP_D_ID
   C_COUNT
End Enum

Private Enum GCOL
   C_DEBIT_D_ID = 0
   C_ACC_ID
   C_EXP_ID
   C_EXP_D_ID
   C_ACC_CODE
   C_ACC_NAME
   C_EXP_BUDGET_TYPE
   C_RESERVE_AMT
   C_REMAIN_RESERVE_AMT
   C_DEBIT_AMT
   C_DIFF_AMT
   C_EXP_NAME
   C_COMP_INS_JOURNAL
   
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg

Private mDebitID As String

Private mBlnPvTypeReserve As Boolean
Private mBudgetYear As String
Private mCurrentBudgetYear As String
Private mDocReqType As String
Private mF128PayPeriodNo As String
Private mF128PayType As String
Private mF128PayTypePAmt As String
Private mFrmSrhDebit As Boolean
Private mJournalId As String
Private mOrgCenterFlag As String
Private mPVType As String
Private mPayType As String
Private mRef109ID As String
Private mRef128ID As String
Private mRef1281ID As String
Private mRefDocDate As String
Private mRefDocID As String
Private mRefDocNo As String
Private mRefDocType As String
Private mReserveID As String
Private mReturnFrom106 As Boolean
Private mTempPvExpDID As String
Private mTempPvExpID As String
Private mTotalDebitAmt As String
Private mReqType As String
Private mMapAccCode As String
Private mCAccJournal As clsAccJournal

Private MasterMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode

Private mRefDocData As clsDebitRefDoc
Private mHasJournal As String

'-- Booboo's announcement --
'ต่อไปหากมีการส่งข้อมูลมายังหน้า หักเงินเพิ่ม ให้เพิ่ม ใน clsDebitRefDoc
'In the future if there're more variable passing to DebitMoney please add in clsDebitRefDoc
Public Property Let P_REF_DOC_DATA(ByVal pValue As clsDebitRefDoc)
   Set mRefDocData = pValue
   
   '------ Temporary ------------------------
   mF128PayTypePAmt = mRefDocData.PAY_TYPE_P_AMT
   mF128PayType = mRefDocData.PAY_TYPE
   
   mRefDocType = mRefDocData.REF_DOC_TYPE
   mRefDocNo = mRefDocData.REF_DOC_NO
   mRefDocDate = mRefDocData.REF_DOC_DATE
   mRefDocID = mRefDocData.REF_DOC_ID
   mRef109ID = mRefDocData.REF_E11_F109_ID
   mRef128ID = mRefDocData.REF_E11_F128_ID
   mDocReqType = mRefDocData.DOC_REQ_TYPE
   mReserveID = mRefDocData.RESERVE_ID
End Property

Public Property Let P_REF_DOC_TYPE(sRefDocType As String)
   mRefDocType = sRefDocType
End Property

Public Property Let P_REF_DOC_NO(sRefDocNO As String)
   mRefDocNo = sRefDocNO
End Property

Public Property Let P_F128_PAY_TYPE(sF128PayType As String)
   mF128PayType = sF128PayType
End Property

Public Property Let P_F128_PAY_TYPE_P_AMT(sF128PayTypePAmt As String)
   mF128PayTypePAmt = sF128PayTypePAmt
End Property

Public Property Let P_REF_DOC_DATE(sRefDocDate As String)
   mRefDocDate = sRefDocDate
End Property

Public Property Let P_REF_DOC_ID(sRefDocID As String)
   mRefDocID = sRefDocID
End Property

Public Property Let P_REF_109_ID(sRef109ID As String)
   mRef109ID = sRef109ID
End Property

Public Property Let P_REF_128_ID(sRef128ID As String)
   mRef128ID = sRef128ID
End Property

Public Property Let P_DOC_REQ_TYPE(sDocReqType As String)
   mDocReqType = sDocReqType
End Property

Public Property Let P_FRM_SRH_DEBIT(bFrmSrhDebit As Boolean)
   mFrmSrhDebit = bFrmSrhDebit
End Property

Public Property Let P_RESERVE_ID(sReserveID As String)
   mReserveID = sReserveID
End Property

Public Property Let P_DEBIT_ID(sDebitID As String)
   mDebitID = sDebitID
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
End Property

Public Property Let P_RETURN_FROM_106(bRetFrm106 As Boolean)
   mReturnFrom106 = bRetFrm106
End Property

Public Property Get P_LOCKUI() As clsLockUI
   Set P_LOCKUI = mLock
End Property

'สำหรับให้ frmACCS106 เรียกเพื่อ query ข้อมูล
'ก่อนปิดหน้าจอและกลับมายัง frmACCS107
Public Sub Invoke_RefDocNoChange()
On Error GoTo ErrHandle

   Call ClearDetailField
   
   If mReturnFrom106 Then
      mReturnFrom106 = False 'Reset
      mLock.UnlockUI
      If Not GetReserveMoney(mReserveID) Then GoTo BEFORE_EXIT
      
      DetailMode = Ready
      Call CalculateTotalAmt
   End If
   
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Invoke_RefDocNoChange")
   Err.Raise gErrhandler.LastErrNo, "Invoke_RefDocNoChange", gErrhandler.LastErrMsg
End Sub

Public Function Prepare_ForDebitMoney() As Boolean
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Function
   End If
   
   If mRefDocData.Org_Code = "" Then
      mskOrgCode.text = gConstOrgFormat
   Else
      mskOrgCode.text = mRefDocData.Org_Code
   End If
   
   txtOrgName.text = mRefDocData.Org_Name
   mCOrg.ORG_ID = mRefDocData.ORG_ID
   mCOrg.ORG_FULLCODE = mRefDocData.Org_Code
   mCOrg.Org_Name = mRefDocData.Org_Name
      
   If mRefDocType = "" Then
      MsgBox "แย่แล้ว หน้า frmACCS105 ไม่ส่ง mRefDocType มาด้วย", vbCritical 'Just For Debug
      GoTo BEFORE_EXIT
   End If
      
   If mRefDocData.BUDGET_YEAR = "" And mRefDocType = gREF_DOC_TYPE_PV And (Not mBlnPvTypeReserve) Then
      'Do Nothing
   ElseIf mRefDocData.BUDGET_YEAR = "" Then
      cboBudgetYear.text = gUser.Default_Budget_Year
   Else
      cboBudgetYear.text = mRefDocData.BUDGET_YEAR
   End If

   mCurrentBudgetYear = cboBudgetYear.text
   '********************************************

   If mRefDocNo <> "" Then
      Call SetControlUI(mRefDocType)
      
      mReserveID = ""
         
      Dim e11_f1281_id As String
      If mDocReqType = gDOC_REQ_TYPE_E11 Then e11_f1281_id = mRefDocID
         
      ' เรียกเงิน พ.1-28 และ ใบสำคัญจ่าย
      Dim sSrhTYPE As String
      Dim sRetDocAMT As String
      
      Select Case mRefDocType
         Case gREF_DOC_TYPE_PV: sSrhTYPE = gSRH_PV
         Case gREF_DOC_TYPE_F128: sSrhTYPE = gSRH_F128
      End Select
      
      Dim f1281_Amt As String
      If Not GetForDebitMoney(mRefDocNo, mReserveID, sSrhTYPE, sRetDocAMT, e11_f1281_id, f1281_Amt) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not mDocReqType = gDOC_REQ_TYPE_E11 Then
         txtPayTypePAmt.text = Format_Number(val(UnFormat_Number(sRetDocAMT)) - val(mF128PayTypePAmt))
      Else
         If mRefDocData.F128_1_PAY_AMT = "" Then
            mRefDocData.F128_1_PAY_AMT = f1281_Amt
         End If
         txtPayTypePAmt.text = Format_Number(mRefDocData.F128_1_PAY_AMT)
      End If
      
      txtPayPeriodNo.text = mRefDocData.PAY_PERIOD_NO
      txtDocAmt.text = sRetDocAMT
      
      If mRefDocType = gREF_DOC_TYPE_F128 Then
         If Not GetReserveMoney(mReserveID) Then
            GoTo BEFORE_EXIT
         End If

         optF128.value = True
         
      ElseIf mRefDocType = gREF_DOC_TYPE_PV Then
         If mBlnPvTypeReserve Then
            If Not GetReserveMoney(mReserveID) Then GoTo BEFORE_EXIT
         End If
            
         optPV.value = True
         
      End If
   
      txtRefDocNo.text = mRefDocNo
   End If
      
   '********************************************

   If mRefDocID <> "" Then
      txtRefDocNo.tag = mRefDocID
   End If
      
   MasterMode = Add
      
   If optF128.value Then
      DetailMode = Ready
   ElseIf optPV.value Then
      If mBlnPvTypeReserve Then
         DetailMode = Ready
      Else
         DetailMode = Initial
      End If
   End If
      
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
      
   Call CalculateTotalAmt
   Call FillDetailData
      
   cmdNewF128.Enabled = False
      
   Prepare_ForDebitMoney = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Prepare_ForDebitMoney")
   Err.Raise gErrhandler.LastErrNo, "Prepare_ForDebitMoney", gErrhandler.LastErrMsg
End Function


'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub initGrid(DocType As String)
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

Dim grdCol_Ratio As Long
Dim ShowID As Boolean
Dim ShowColumn As Boolean

   ShowID = False
   
   Select Case (DocType)
      Case gREF_DOC_TYPE_PV
         If mBlnPvTypeReserve Then
            grdCol_Ratio = 70
            ShowColumn = True
         Else
            grdCol_Ratio = 130
            ShowColumn = False
         End If
      Case gREF_DOC_TYPE_F128
         grdCol_Ratio = 70
         ShowColumn = True
   End Select

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DB_D_ID", 10, jgexAlignCenter, , , ShowID)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ACC_ID", 10, jgexAlignCenter, , , ShowID)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXP_ID", 10, jgexAlignCenter, , , ShowID)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXP_D_ID", 10, jgexAlignCenter, , , ShowID)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรหัสบัญชี", grdCol_Ratio, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทงบประมาณ", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่กันงบไว้", 30, jgexAlignRight, , , ShowColumn)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 30, jgexAlignRight, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่จ่ายจริง", 30, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผลต่าง", 30, jgexAlignRight, , , ShowColumn)

   m_TotalWidth = 200 + IIf(ShowID, 4, 0)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function GetData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim pData() As String
   Dim i As Long
   Dim sServiceName As String
   Dim clsPipe As clsPipeData
   Dim sInvDate As String

   Dim outDocAmt As String

   GetData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   'เพิ่ม 26/2/2562
   mF128PayTypePAmt = ""
   mF128PayType = ""
   mRefDocType = ""
   mRefDocNo = ""
   mRefDocDate = ""
   mRefDocID = ""
   mRef109ID = ""
   mRef128ID = ""
   mDocReqType = ""
   mReserveID = ""
   
   sServiceName = "A1_GetDebitMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_ID", mDebitID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   mskOrgCode.text = Format_OrgAddress(SASDGetValue(gSaSc, lngSout, "ORG_FULLCODE"))
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   txtOrgName.text = mCOrg.Org_Name
   mOrgCenterFlag = SASDGetValue(gSaSc, lngSout, "ORG_CENTER_FLAG")
   
   mF128PayType = SASDGetValue(gSaSc, lngSout, "PAY_TYPE")
   mRefDocType = SASDGetValue(gSaSc, lngSout, "REF_TYPE")
   mDocReqType = SASDGetValue(gSaSc, lngSout, "DOC_REQ_TYPE")
   
   Call SetControlUI(mRefDocType)
   
   outDocAmt = SASDGetValue(gSaSc, lngSout, "DOC_AMT")
   
   mF128PayPeriodNo = SASDGetValue(gSaSc, lngSout, "PAY_PERIOD_NO")
   mF128PayTypePAmt = SASDGetValue(gSaSc, lngSout, "PAY_TYPE_P_AMT")
   
   txtPayPeriodNo.text = mF128PayPeriodNo
   If mDocReqType = gDOC_REQ_TYPE_E11 Then
      txtPayTypePAmt.text = Format_Number(val(SASDGetValue(gSaSc, lngSout, "F128_1_PAY_AMT")))
   Else
      txtPayTypePAmt.text = Format_Number(val(outDocAmt) - val(mF128PayTypePAmt))
   End If
   
   txtFineAmt.text = Format_Number(SASDGetValue(gSaSc, lngSout, "FINE_AMT"))

   mDebitID = SASDGetValue(gSaSc, lngSout, "DEBIT_ID")
   mJournalId = SASDGetValue(gSaSc, lngSout, "JOURNAL_ID")
   cboBudgetYear.text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   mCOrg.ORG_ID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   
   mskDebitDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DEBIT_DATE"))
   
   If mRefDocType = gREF_DOC_TYPE_PV Then
      mRefDocID = SASDGetValue(gSaSc, lngSout, "PV_ID")
   ElseIf mRefDocType = gREF_DOC_TYPE_F128 Then
      If mDocReqType = gDOC_REQ_TYPE_A1 Then
         mRefDocID = SASDGetValue(gSaSc, lngSout, "F128_ID")
      ElseIf mDocReqType = gDOC_REQ_TYPE_E6 Then
         mRefDocID = SASDGetValue(gSaSc, lngSout, "E6_F128_ID")
      ElseIf mDocReqType = gDOC_REQ_TYPE_E10 Then
         mRefDocID = SASDGetValue(gSaSc, lngSout, "E10_F128_ID")
      ElseIf mDocReqType = gDOC_REQ_TYPE_E11 Then
         mRefDocID = SASDGetValue(gSaSc, lngSout, "E11_F128_1_ID")
         mRef109ID = SASDGetValue(gSaSc, lngSout, "E11_F109_ID")
         mRef128ID = SASDGetValue(gSaSc, lngSout, "E11_F128_ID")
      End If
   End If

   txtRefDocNo.text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   txtDocAmt.text = Format_Number(outDocAmt)
   lblCompounded.Caption = SASDGetValue(gSaSc, lngSout, "COMPOUND_DESC")
   
   txtRemark.text = SASDGetValue(gSaSc, lngSout, "REMARK")
   txtInvNo.text = SASDGetValue(gSaSc, lngSout, "INV_DOC_NO")
   sInvDate = SASDGetValue(gSaSc, lngSout, "INV_DOC_DATE")
     
   If sInvDate <> "" Then
      mskDate.text = ThaiDate(sInvDate)
   Else
      mskDate.text = gConstMskDate
   End If
   
   cboName.text = SASDGetValue(gSaSc, lngSout, "DEBIT_BUDGET_NAME")
   mReserveID = SASDGetValue(gSaSc, lngSout, "RESERVE_ID")
   txtF101No.text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   
   mReqType = SASDGetValue(gSaSc, lngSout, "REQ_TYPE")
   If mReqType = "1" Then
        optReqType1.value = True
        optReqType2.value = False
   ElseIf mReqType = "2" Then
        optReqType1.value = False
        optReqType2.value = True
   End If
   
   mMapAccCode = SASDGetValue(gSaSc, lngSout, "MAP_ACC_CODE")
   
   If mReqType = "" Then fraReqType.Visible = False
   
   txtCreateUser.text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
     
   Dim dblTotalDebitAmt As Double
   Dim DtlCnt As Long

   DtlCnt = val(SASDGetValue(gSaSc, lngSout, "DROW_CNT"))
   
   Set clsPipe = New clsPipeData
   With clsPipe
      
      Call .init(gSaSc, ColumnPipe, DtlCnt, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_DEBIT_D_ID, "DEBIT_D_ID")
      Call .SetValue(GCOL.C_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL.C_EXP_ID, "EXP_ID")
      Call .SetValue(GCOL.C_EXP_D_ID, "EXP_D_ID")
      Call .SetValue(GCOL.C_EXP_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(GCOL.C_ACC_CODE, "ACC_CODE")
      Call .SetValue(GCOL.C_ACC_NAME, "ACC_NAME")
      Call .SetValue(GCOL.C_RESERVE_AMT, "RESERVE_AMT")
      Call .SetValue(GCOL.C_DEBIT_AMT, "DEBIT_AMT")
      Call .SetValue(GCOL.C_DIFF_AMT, "DIFF_AMT")
      Call .SetValue(GCOL.C_EXP_NAME, "EXP_NAME")
      Call .SetValue(GCOL.C_COMP_INS_JOURNAL, "COMP_INS_JOURNAL")
      Call .SetValue(GCOL.C_REMAIN_RESERVE_AMT, "REMAIN_RESERVE_AMT")
        
      ReDim pData(GCOL.C_COUNT) As String
      
      For i = 1 To DtlCnt
         pData(GCOL.C_DEBIT_D_ID) = .GetValue(GCOL.C_DEBIT_D_ID)
         pData(GCOL.C_ACC_ID) = .GetValue(GCOL.C_ACC_ID)
         pData(GCOL.C_EXP_ID) = .GetValue(GCOL.C_EXP_ID)
         pData(GCOL.C_EXP_D_ID) = .GetValue(GCOL.C_EXP_D_ID)
         pData(GCOL.C_ACC_CODE) = .GetValue(GCOL.C_ACC_CODE)
         pData(GCOL.C_ACC_NAME) = .GetValue(GCOL.C_ACC_NAME)
         
         pData(GCOL.C_EXP_BUDGET_TYPE) = .GetValue(GCOL.C_EXP_BUDGET_TYPE)
         Select Case pData(GCOL.C_EXP_BUDGET_TYPE)
            Case CONST_BUDGET_TYPE_I
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
            Case CONST_BUDGET_TYPE_O
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
            Case CONST_BUDGET_TYPE_P
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
            Case CONST_BUDGET_TYPE_H
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
            Case CONST_BUDGET_TYPE_E
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
         End Select
         
         pData(GCOL.C_RESERVE_AMT) = .GetValue(GCOL.C_RESERVE_AMT)
         pData(GCOL.C_DEBIT_AMT) = .GetValue(GCOL.C_DEBIT_AMT)
         pData(GCOL.C_DIFF_AMT) = .GetValue(GCOL.C_DIFF_AMT)
         pData(GCOL.C_DEBIT_AMT) = Format_Number(pData(GCOL.C_DEBIT_AMT))
         pData(GCOL.C_RESERVE_AMT) = Format_Number(pData(GCOL.C_RESERVE_AMT))
         
         If mF128PayType = CONST_PAY_TYPE_P And val(pData(GCOL.C_DIFF_AMT)) = 0 Then
            pData(GCOL.C_DIFF_AMT) = ""
         Else
            pData(GCOL.C_DIFF_AMT) = Format_Number(pData(GCOL.C_DIFF_AMT))
         End If
         
         pData(GCOL.C_EXP_NAME) = .GetValue(GCOL.C_EXP_NAME)
         pData(GCOL.C_COMP_INS_JOURNAL) = .GetValue(GCOL.C_COMP_INS_JOURNAL)
         
         pData(GCOL.C_REMAIN_RESERVE_AMT) = Format_Number(.GetValue(GCOL.C_REMAIN_RESERVE_AMT))
         
         ' Summary of Debit Amount
         dblTotalDebitAmt = dblTotalDebitAmt + val(UnFormat_Number(pData(GCOL.C_DEBIT_AMT)))
         
         mCArray.Add pData
         
      Next i
   
   End With
   
   mTotalDebitAmt = CStr(dblTotalDebitAmt)
   
   mCGridEX.Rebind
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function GetForDebitMoney(ByVal sDocNo As String, _
                                  ByRef sReserveID As String, _
                                  Optional ByVal SrhOptions As String, _
                                  Optional ByRef pRetDocAmt As String, _
                                  Optional ByVal e11_f1281_id As String, _
                                  Optional ByRef pF1281_PayAmt As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

GetForDebitMoney = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A1_LstForDebitMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SRH_OPTION", SrhOptions) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", IIf(e11_f1281_id = "", sDocNo, "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E11_F128_1_ID", e11_f1281_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO_LIKE", "N") Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   sReserveID = GetParam(SASDGetValue(gSaSc, lngSout, "RESERVE_ID"), 1, False)
   mDocReqType = GetParam(SASDGetValue(gSaSc, lngSout, "REQ_DOC_TYPE"), 1, False)
   mRefDocNo = GetParam(SASDGetValue(gSaSc, lngSout, "DOC_NO"), 1, False)
   mRef109ID = GetParam(SASDGetValue(gSaSc, lngSout, "E11_F109_ID"), 1, False)
   mRef128ID = GetParam(SASDGetValue(gSaSc, lngSout, "E11_F128_ID"), 1, False)
   pF1281_PayAmt = GetParam(SASDGetValue(gSaSc, lngSout, "F128_1_PAY_AMT"), 1, False)
   
Dim tDocAmt As String

   tDocAmt = GetParam(SASDGetValue(gSaSc, lngSout, "DOC_AMT"), 1, False)
   pRetDocAmt = Format_Number(tDocAmt)
   
GetForDebitMoney = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function GetReserveMoney(sReserveID As String) As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim i As Long
   Dim sServiceName As String
   Dim clsPipe As clsPipeData
   Dim pData() As String
   Dim rowCount As Long

   GetReserveMoney = False

   sServiceName = "A1_GetReserveMoney"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "RESERVE_ID", sReserveID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   txtF101No.text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, "DETIAL_COUNT"))
   lblCompounded.Caption = SASDGetValue(gSaSc, lngSout, "COMPOUND_DESC")
   
   Set clsPipe = New clsPipeData
   With clsPipe

      Call .init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, lngSout)
      Call .SetValue(GCOL.C_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL.C_EXP_ID, "EXP_ID")
      Call .SetValue(GCOL.C_ACC_CODE, "ACC_CODE")
      Call .SetValue(GCOL.C_ACC_NAME, "ACC_NAME")
      Call .SetValue(GCOL.C_EXP_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(GCOL.C_RESERVE_AMT, "RESERVE_AMT")
      Call .SetValue(GCOL.C_EXP_NAME, "EXP_NAME")
      Call .SetValue(GCOL.C_EXP_D_ID, "EXP_D_ID")
      Call .SetValue(GCOL.C_COMP_INS_JOURNAL, "COMP_INS_JOURNAL")
   
      Call .SetValue(GCOL.C_REMAIN_RESERVE_AMT, "REMAIN_RESERVE_AMT")

      ReDim pData(GCOL.C_COUNT) As String
   
      For i = 1 To rowCount
         pData(GCOL.C_ACC_ID) = .GetValue(GCOL.C_ACC_ID)
         pData(GCOL.C_EXP_ID) = .GetValue(GCOL.C_EXP_ID)
         pData(GCOL.C_EXP_D_ID) = .GetValue(GCOL.C_EXP_D_ID)
      
         pData(GCOL.C_ACC_CODE) = .GetValue(GCOL.C_ACC_CODE)
         pData(GCOL.C_ACC_NAME) = .GetValue(GCOL.C_ACC_NAME)
      
         pData(GCOL.C_EXP_BUDGET_TYPE) = .GetValue(GCOL.C_EXP_BUDGET_TYPE)
         Select Case pData(GCOL.C_EXP_BUDGET_TYPE)
            Case CONST_BUDGET_TYPE_I
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
            Case CONST_BUDGET_TYPE_O
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
            Case CONST_BUDGET_TYPE_P
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
            Case CONST_BUDGET_TYPE_H
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
            Case CONST_BUDGET_TYPE_E
               pData(GCOL.C_EXP_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
         End Select
      
         pData(GCOL.C_RESERVE_AMT) = Format_Number(.GetValue(GCOL.C_RESERVE_AMT))
         pData(GCOL.C_DEBIT_AMT) = Format_Number(.GetValue(GCOL.C_DEBIT_AMT))
         pData(GCOL.C_DIFF_AMT) = Format_Number(val(UnFormat_Number(pData(GCOL.C_RESERVE_AMT))) - val(UnFormat_Number(pData(GCOL.C_DEBIT_AMT))))
      
         pData(GCOL.C_EXP_NAME) = .GetValue(GCOL.C_EXP_NAME)
         pData(GCOL.C_COMP_INS_JOURNAL) = .GetValue(GCOL.C_COMP_INS_JOURNAL)
      
         pData(GCOL.C_REMAIN_RESERVE_AMT) = Format_Number(.GetValue(GCOL.C_REMAIN_RESERVE_AMT))
      
         mCArray.Add pData
      Next i
   
   End With
   
   mCGridEX.Rebind

   GetReserveMoney = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetReserveMoney")
   Err.Raise gErrhandler.LastErrNo, "GetReserveMoney", gErrhandler.LastErrMsg
End Function

Private Function GetAmtMoney_By_ACC(Optional oAccID As String, Optional oAccCode As String, Optional ByRef RetMoney As String, Optional pExpID As String, Optional ShowMultiExpLookup As Boolean) As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim rowCount As Long
   Dim i As Long
   Dim clsPipe As clsPipeData

   Dim sExpBudgetType As String
   Dim lngSelectedRow As Long
   Dim frm As frmACCS184

   GetAmtMoney_By_ACC = False

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTIONS", "B") Then GoTo BEFORE_EXIT
   
   If oAccID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "ACC_ID", oAccID) Then GoTo BEFORE_EXIT
   End If
   
   If pExpID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "EXP_ID", pExpID) Then GoTo BEFORE_EXIT
   End If
   
   If oAccCode <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "ACC_CODE", oAccCode) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstExpenseMoney", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   lngSelectedRow = 1
   
   If ShowMultiExpLookup Then
      If rowCount > 1 Then
         Set frm = New frmACCS184
         Load frm
         frm.init (lngSout)
         frm.Show vbModal
      
         If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
         lngSelectedRow = frm.P_SELECTED_ROW
            
         Unload frm
      End If
   End If

   Set clsPipe = New clsPipeData
   With clsPipe
   
      Call .init(gSaSc, ColumnPipe, rowCount, GACC.C_COUNT, lngSout)
      
      Call .SetValue(GACC.C_ACC_ID, "ACC_ID")
      Call .SetValue(GACC.C_ACC_CODE, "ACC_CODE")
      Call .SetValue(GACC.C_ACC_NAME, "ACC_NAME")
      Call .SetValue(GACC.C_EXP_NAME, "EXP_NAME")
      Call .SetValue(GACC.C_EXP_ID, "EXP_ID")
      Call .SetValue(GACC.C_EXP_D_ID, "EXP_D_ID")
      Call .SetValue(GACC.C_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(GACC.C_AVAILABLE_BALANCE, "AVAILABLE_BALANCE")
      
      For i = 1 To lngSelectedRow
         txtAccCode.text = .GetValue(GACC.C_ACC_CODE)
         txtAccCode.tag = .GetValue(GACC.C_ACC_ID)
         txtAccName.text = .GetValue(GACC.C_ACC_NAME)
         
         mTempPvExpID = .GetValue(GACC.C_EXP_ID)
         mTempPvExpDID = .GetValue(GACC.C_EXP_D_ID)
         txtExpenseName.text = .GetValue(GACC.C_EXP_NAME)
         
         RetMoney = .GetValue(GACC.C_AVAILABLE_BALANCE)
         
         sExpBudgetType = .GetValue(GACC.C_BUDGET_TYPE)
         
         Select Case sExpBudgetType
            Case CONST_BUDGET_TYPE_P
               txtExpBudgetType.text = CONST_TEXT_BUDGET_TYPE_P
            Case CONST_BUDGET_TYPE_I
               txtExpBudgetType.text = CONST_TEXT_BUDGET_TYPE_I
            Case CONST_BUDGET_TYPE_O
               txtExpBudgetType.text = CONST_TEXT_BUDGET_TYPE_O
            Case CONST_BUDGET_TYPE_H
               txtExpBudgetType.text = CONST_TEXT_BUDGET_TYPE_H
            Case CONST_BUDGET_TYPE_E
               txtExpBudgetType.text = CONST_TEXT_BUDGET_TYPE_E
         End Select

      Next i
   
   End With
   
   GetAmtMoney_By_ACC = True
   
BEFORE_EXIT:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Set frm = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetExp")
   Err.Raise gErrhandler.LastErrNo, "LoadGetExp", gErrhandler.LastErrMsg
End Function

Private Function DeleteToDB() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String
DeleteToDB = False

   sServiceName = "A1_DelDebitMoney"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_ID", mDebitID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   Call mCAccJournal.AddVar_InsAcc(lngSin)
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   DeleteToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteToDB")
   Err.Raise gErrhandler.LastErrNo, "DeleteToDB", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim blnRequire As Boolean
   Dim chkDateStr As String
   
   ValidateData = False

   If cboBudgetYear.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode.text <> gConstOrgAddressFormat Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode, IIf(gUser.IsOrgCenter, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.Org_Name
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, " หน่วยงาน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDebitDate.text, lblDocDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskDebitDate.Visible = True And mskDebitDate.Enabled = True Then
         mskDebitDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optF128.value Then
      chkDateStr = "วันที่ พ.1-28 (" & ThaiDate(mRefDocDate) & ")"
   Else
      chkDateStr = "วันที่ใบสำคัญจ่าย (" & ThaiDate(mRefDocDate) & ")"
   End If
   
   If Not AccValidate_Date_Compare(mskDebitDate.text, ThaiDate(mRefDocDate), lblDocDate.Caption, chkDateStr, DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDebitDate.Visible = True And mskDebitDate.Enabled = True Then
         mskDebitDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtRefDocNo.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRefDocNo.Visible = True And txtRefDocNo.Enabled = True Then
         txtRefDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(Trim$(txtDocAmt.text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAmount.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocAmt.Visible = True And txtDocAmt.Enabled = True Then
         txtDocAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optF128.value Then
      If Not AccValidate_Lengh(txtInvNo.text, lblInvNo.Caption, 1, 20, True) Then
         mLock.UnlockUI
         If txtInvNo.Visible And txtInvNo.Enabled Then
            txtInvNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date(mskDate.text, lblInvDate.Caption, True) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
       If mskDate.text <> gConstMskDate Then
         If Not AccValidate_Date_Compare(mskDate.text, ThaiDate(mRefDocDate), lblInvDate.Caption, chkDateStr, DATECMP_LESSER) Then
            mLock.UnlockUI
            If mskDate.Visible = True And mskDate.Enabled = True Then
               mskDate.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   
   Else
      blnRequire = False
      If mskDate.text <> gConstMskDate Then
         blnRequire = True
      End If
      If Not AccValidate_Lengh(txtInvNo.text, lblInvNo.Caption, 0, 20, blnRequire) Then
         mLock.UnlockUI
         If txtInvNo.Visible And txtInvNo.Enabled Then
            txtInvNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
         
      blnRequire = False
      If txtInvNo.text <> "" Then
         blnRequire = True
      End If
      If Not AccValidate_Date(mskDate.text, lblInvDate.Caption, blnRequire) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If mskDate.text <> gConstMskDate Then
            If Not AccValidate_Date_Compare(mskDate.text, ThaiDate(mRefDocDate), lblInvDate.Caption, chkDateStr, DATECMP_LESSER) Then
               mLock.UnlockUI
               If mskDate.Visible = True And mskDate.Enabled = True Then
                  mskDate.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If
       
   If cboName.text = "" Then
      MsgBox GetMsg(Missing_Data, lblName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboName.Visible And cboName.Enabled Then
         cboName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   '13/02/2562
    If (gUser.ORG_CENTER = "Y" And (optReqType1.value = False And optReqType2.value = False)) Then
        MsgBox GetMsg(Missing_Data, lblReqType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
        mLock.UnlockUI
        If optReqType1.Visible And optReqType1.Enabled Then
           optReqType1.SetFocus
        End If
        GoTo BEFORE_EXIT
   End If
   
   If (gUser.ORG_CENTER = "N" And (optReqType1.value = False And optReqType2.value = False)) Then
        MsgBox GetMsg(Missing_Data, lblReqType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
        mLock.UnlockUI
        If optReqType2.Visible And optReqType2.Enabled Then
           optReqType2.SetFocus
        End If
        GoTo BEFORE_EXIT
   End If
   
   If mRefDocType = gREF_DOC_TYPE_PV And grdData.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, " รายการหักเงิน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAddDetail.Visible = True And cmdAddDetail.Enabled = True Then
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(Trim$(txtTotalPayAmt.text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPayAmt.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPayAmt.Visible = True And txtPayAmt.Enabled = True Then
         txtPayAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mF128PayType <> CONST_PAY_TYPE_P Then
      If mDocReqType <> gDOC_REQ_TYPE_E11 Then
         If val(UnFormat_Number(Trim$(txtTotalPayAmt.text))) <> val(UnFormat_Number(Trim$(txtDocAmt.text))) Then
            Call GetResMsg(0, "จำนวนเงินที่จ่ายจริง ไม่เท่ากับ จำนวนเงินในเอกสาร โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            With txtPayAmt
              If .Visible And .Enabled Then .SetFocus
            End With
            GoTo BEFORE_EXIT
         End If
      Else
         If val(UnFormat_Number(Trim$(txtTotalPayAmt.text))) <> val(UnFormat_Number(Trim$(txtPayTypePAmt.text))) Then
            Call GetResMsg(0, "จำนวนเงินที่จ่ายจริง ไม่เท่ากับ จำนวนเงินที่ตรวจรับ โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            With txtPayAmt
              If .Visible And .Enabled Then .SetFocus
            End With
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      Dim dblF128_1_PayAmt As Double
      Dim dblPayRemainAmt As Double
      Dim dblPayAmt As Double
      
      dblF128_1_PayAmt = val(UnFormat_Number(txtPayTypePAmt.text))
      dblPayRemainAmt = val(mTotalDebitAmt) + val(UnFormat_Number(txtPayTypePAmt.text))
      dblPayAmt = val(UnFormat_Number(Trim$(txtTotalPayAmt.text)))
      If mDocReqType = gDOC_REQ_TYPE_E11 Then
         If dblPayAmt <> dblF128_1_PayAmt Then
            Call GetResMsg(0, "จำนวนเงินที่จะหักงบไม่เท่ากับจำนวนเงินที่ตรวจรับ", , _
               vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            With txtPayAmt
              If .Visible And .Enabled Then .SetFocus
            End With
            GoTo BEFORE_EXIT
         End If
      Else
         If dblPayAmt > dblPayRemainAmt Then
            Call GetResMsg(0, "จำนวนเงินที่จะหักงบมากกว่าจำนวนเงินที่ค้างจ่าย", , _
               vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtPayAmt.Visible = True And txtPayAmt.Enabled = True Then
               txtPayAmt.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   Call cls.AddCombo(cboName)
   
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub CalculateTotalAmt()
On Error GoTo ErrHandle
Dim TotalReserve As Double
Dim TotalDiff As Double
Dim TotalPay As Double
Dim TotalRemain As Double
Dim i As Integer

   For i = 1 To mCArray.ItemCount
      TotalReserve = TotalReserve + UnFormat_Number(mCArray(i, GCOL.C_RESERVE_AMT))
      TotalDiff = TotalDiff + UnFormat_Number(mCArray(i, GCOL.C_DIFF_AMT))
      TotalPay = TotalPay + UnFormat_Number(mCArray(i, GCOL.C_DEBIT_AMT))
   Next i
   
   If grdData.ItemCount > 0 Then
      txtTotalReserveAmt.text = Format_Number(TotalReserve)
      txtTotalDiffAmt.text = Format_Number(TotalDiff)
      txtTotalPayAmt.text = Format_Number(TotalPay)
   Else
      txtTotalReserveAmt.text = ""
      txtTotalDiffAmt.text = ""
      txtTotalPayAmt.text = ""
   End If
   
   TotalRemain = TotalReserve - TotalPay
   
'   txtPayTypePAmt.text = Format_Number(TotalRemain)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotalAmt")
   Err.Raise gErrhandler.LastErrNo, "CalculateTotalAmt", gErrhandler.LastErrMsg
End Sub

Private Sub ClearHeader(Optional ByVal DefaultUserOrg As Boolean = True)
On Error GoTo ErrHandle

   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If
   
   mskDebitDate.text = gConstMskDate
   
   Set mCOrg = New clsOrg

   If DefaultUserOrg Then
      Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mCOrg)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearHeader", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   
   mDebitID = ""
   txtRefDocNo.text = ""
   txtDocAmt.text = ""
   mOrgCenterFlag = ""
   
   txtF101No.text = ""
   txtRemark.text = ""
   
   mCArray.Clear
   mCGridEX.Rebind
   
   txtTotalReserveAmt.text = ""
   txtTotalPayAmt.text = ""
   txtTotalDiffAmt.text = ""
   
   txtInvNo.text = ""
   mskDate.text = gConstMskDate
   cboName.text = ""
   
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""
   
   lblCompounded.Caption = ""
   
   txtPayPeriodNo.text = ""
   txtPayTypePAmt.text = ""
   
   txtFineAmt.text = ""
   '25/2/2562
   mF128PayTypePAmt = ""
   mF128PayType = ""
   mRefDocType = ""
   mRefDocNo = ""
   mRefDocDate = ""
   mRefDocID = ""
   mRef109ID = ""
   mRef128ID = ""
   mDocReqType = ""
   mReserveID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle

   txtAccCode.text = ""
   txtAccCode.tag = ""
   txtAccName.text = ""
   
   txtExpBudgetType.text = ""
   txtExpenseName.text = ""
   
   txtRemainAmtBF.text = ""
   txtReserveAmt.text = ""
   txtRemainAmt.text = ""
   
   txtPayAmt.text = ""
   txtDiffAmt.text = ""
   
   txtRemainReserveAmt.text = ""
   
   lblCompounded.Caption = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   '13/02/2562
    'If gUser.ORG_CENTER = "Y" Then
        lblReqType.Visible = True
        optReqType1.Visible = True
        optReqType2.Visible = True
 '   Else
    '    lblReqType.Visible = False
   ' '    optReqType2.value = True
     '   optReqType1.Visible = False
     '   optReqType2.Visible = False
      '  mReqType = "2"
  '  End If
         
   Select Case ScrMode
      Case Initial
         cboBudgetYear.Enabled = False
         
         mskOrgCode.Enabled = False
         txtOrgName.Enabled = False
         cmdFindOrg.Enabled = False
         
         mskDebitDate.Enabled = False
         optPV.Enabled = False
         optF128.Enabled = False
         
         txtInvNo.Enabled = False
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cboName.Enabled = False

         txtRemark.Enabled = False
         optReqType1.Enabled = False
         optReqType2.Enabled = False
         grdData.Enabled = False
         
         cmdFindRefDocNo.Enabled = False
         cmdCalen.Enabled = False
         cmdNewF128.Enabled = False
         txtFineAmt.Enabled = False
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
      Case Ready
         cboBudgetYear.Enabled = False
         
         mskOrgCode.Enabled = False
         cmdFindOrg.Enabled = False
         
         mskDebitDate.Enabled = False
         optPV.Enabled = False
         optF128.Enabled = False
         
         txtInvNo.Enabled = False
         mskDate.Enabled = False
         cmdDate.Enabled = False
         cboName.Enabled = False
         
         txtRemark.Enabled = False
         optReqType1.Enabled = False
         optReqType2.Enabled = False
         grdData.Enabled = True

         cmdFindRefDocNo.Enabled = False
         cmdCalen.Enabled = False
         cmdNewF128.Enabled = False
         txtFineAmt.Enabled = False
         
         If mJournalId <> "" Then
            cmdDetail.Visible = True
            cmdDetail.Enabled = True
         Else
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
         End If
         
      Case Add
         If optF128.value Then
            cmdNewF128.Enabled = True
         End If
         
         cboBudgetYear.Enabled = True
         
         If gUser.ORG_CENTER = "Y" Then
            mskOrgCode.Enabled = True
            cmdFindOrg.Enabled = True
           ' optReqType1.Enabled = True
         '   optReqType2.Enabled = True
         Else
            mskOrgCode.Enabled = False
            cmdFindOrg.Enabled = False
         '   optReqType1.Enabled = False
         '   optReqType2.Enabled = False
         End If
         '13/02/2561
         
         optReqType1.Enabled = True
         optReqType2.Enabled = True
            
         mskDebitDate.Enabled = True
         optPV.Enabled = True
         optF128.Enabled = True
         
         txtInvNo.Enabled = True
         mskDate.Enabled = True
         cmdDate.Enabled = True
         cboName.Enabled = True
         
         txtRemark.Enabled = True
         grdData.Enabled = False

         cmdFindRefDocNo.Enabled = True
         cmdCalen.Enabled = True
         
         txtFineAmt.Enabled = True
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
         'ปิดหัว
         If mFrmSrhDebit Then
            Call EnableFormHeader
         End If
         
      Case Edit
         cboBudgetYear.Enabled = False
         
         If optF128.value Then
            cmdNewF128.Enabled = False
         End If
         
         mskOrgCode.Enabled = False
         cmdFindOrg.Enabled = False
         
         mskDebitDate.Enabled = False
         optPV.Enabled = False
         optF128.Enabled = False
         
         txtInvNo.Enabled = True
         mskDate.Enabled = True
         cmdDate.Enabled = True
         cboName.Enabled = True
         
         txtRemark.Enabled = True
         grdData.Enabled = False

         cmdFindRefDocNo.Enabled = False
         cmdCalen.Enabled = False
         txtFineAmt.Enabled = True
         
         '13/02/2562
        ' If gUser.ORG_CENTER = "Y" Then
           optReqType1.Enabled = True
           optReqType2.Enabled = True
        ' Else
         '   optReqType1.Enabled = False
          '  optReqType2.Enabled = False
        ' End If
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         
   End Select
   
   If (gUser.ORG_CENTER = "Y" And mCOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mCOrg.ORG_ID) Then
'      cmdDelete.Enabled = cBoolTag(cmdDelete.Tag)
'      cmdEdit.Enabled = cBoolTag(cmdEdit.Tag)
   Else
      cmdDelete.Enabled = False
      cmdEdit.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ByVal Detail_Mode As Enum_ScrMode)
On Error GoTo ErrHandle
'Dim CaseDocType As String

   txtAccCode.Enabled = False
   txtAccName.Enabled = False
   cmdSrhAccCode.Enabled = False

   Select Case (Detail_Mode)
      Case Initial:
      
         If mJournalId = "" Then
            cmdDetail.Enabled = False: cmdDetail.Visible = False
         Else
            cmdDetail.Enabled = True: cmdDetail.Visible = True
         End If
         
         If optF128.value Then
            cmdAddDetail.Visible = False: cmdAddDetail.Enabled = False
            cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         ElseIf optPV.value Then
            If mBlnPvTypeReserve Then
               cmdAddDetail.Visible = False: cmdAddDetail.Enabled = False
               cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
            Else
               cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
               cmdDeleteDetail.Visible = True
               
               If MasterMode = Initial And Trim$(txtRefDocNo.text) <> "" Then
                  cmdAddDetail.Enabled = False
                  cmdDeleteDetail.Enabled = False
                  cmdDetail.Enabled = False: cmdDetail.Visible = False
               ElseIf (MasterMode = Add Or MasterMode = Edit) And Trim$(txtRefDocNo.text) <> "" Then
                  cmdAddDetail.Enabled = True
                  cmdDeleteDetail.Enabled = False
                  cmdDetail.Enabled = False: cmdDetail.Visible = False
               Else
                  cmdAddDetail.Enabled = False
                  cmdDeleteDetail.Enabled = False
               End If
            End If
         End If

         cmdEditDetail.Visible = True: cmdEditDetail.Enabled = False
     
         cmdSaveDetail.Enabled = False: cmdSaveDetail.Visible = False
         cmdCancelDetail.Enabled = False: cmdCancelDetail.Visible = False
         
        If MasterMode = Ready And mJournalId <> "" Then
            cmdDetail.Enabled = True: cmdDetail.Visible = True
        Else
           cmdDetail.Enabled = False: cmdDetail.Visible = False
        End If
         
         txtAccCode.Enabled = False
         txtAccName.Enabled = False
         
         txtPayAmt.Enabled = False
         cmdSrhAccCode.Enabled = False
         
      Case Ready:
         
         cmdAddDetail.Enabled = True
         
         cmdEditDetail.Visible = True: cmdEditDetail.Enabled = True
         
         If optPV.value Then
            If Not mBlnPvTypeReserve Then
               cmdDeleteDetail.Visible = True
               cmdDeleteDetail.Enabled = True
            End If
         End If
         
         cmdSaveDetail.Enabled = False: cmdSaveDetail.Visible = False
         cmdCancelDetail.Enabled = False: cmdCancelDetail.Visible = False
         
         If MasterMode = Ready And mJournalId <> "" Then
            cmdDetail.Enabled = True: cmdDetail.Visible = True
         Else
            cmdDetail.Enabled = False: cmdDetail.Visible = False
         End If
                 
         grdData.Enabled = True
         
         If optPV.value Then
            If Not mBlnPvTypeReserve Then
               txtAccCode.Enabled = False
               txtAccName.Enabled = False
               cmdSrhAccCode.Enabled = False
            End If
         End If
         
         txtPayAmt.Enabled = True
         
      Case Add:
         txtAccCode.Enabled = True
         cmdSrhAccCode.Enabled = True
         txtRefDocNo.Enabled = False
         
         cmdAddDetail.Enabled = False
         
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
         
         cmdDetail.Enabled = False: cmdDetail.Visible = False
         
         If optPV.value Then
            If Not mBlnPvTypeReserve Then
               txtAccCode.Enabled = True
               txtAccName.Enabled = False
               cmdSrhAccCode.Enabled = True
               
               txtPayAmt.Enabled = True
            End If
         End If
         
         grdData.Enabled = False
         
      Case Edit:
         txtAccCode.Enabled = True
         cmdSrhAccCode.Enabled = True
         txtRefDocNo.Enabled = False
         
         cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
         cmdDetail.Enabled = False: cmdDetail.Visible = False
         
         If optPV.value Then
            If Not mBlnPvTypeReserve Then
               txtAccCode.Enabled = True
               txtAccName.Enabled = False
               cmdSrhAccCode.Enabled = True
               
               txtPayAmt.Enabled = True
            End If
         End If
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFindOrg, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
      
   Call SetCtrlProperty(mskDebitDate, TabIndex)
   Call SetCtrlProperty(cmdCalen, TabIndex)
   Call SetCtrlProperty(optPV, TabIndex)
   Call SetCtrlProperty(optF128, TabIndex)
   Call SetSmartTextBoxProperty(txtPayPeriodNo, TabIndex, True, eNumberOnly, , Align_Center) ' NEW ON 20120830
   Call SetSmartTextBoxProperty(txtF101No, TabIndex, True)
   Call SetCtrlProperty(cmdNewF128, TabIndex)
   
   Call SetSmartTextBoxProperty(txtRefDocNo, TabIndex, True)
   Call SetCtrlProperty(cmdFindRefDocNo, TabIndex, False)
   
   Call SetSmartTextBoxProperty(txtDocAmt, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtPayTypePAmt, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtFineAmt, TabIndex, , eCurrency)
   
   Call SetSmartTextBoxProperty(txtInvNo, TabIndex, True, eNormal, 20, Align_Left)
   Call SetCtrlProperty(mskDate, TabIndex, False)
   Call SetCtrlProperty(cmdDate, TabIndex, False)
   Call SetCtrlProperty(cboName, TabIndex, False)
   
   Call SetSmartTextBoxProperty(txtRemark, TabIndex, , , gMaxLengthRemark250)
   Call SetCtrlProperty(optReqType1, TabIndex)
   Call SetCtrlProperty(optReqType2, TabIndex)
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetSmartTextBoxProperty(txtAccCode, TabIndex, , , gMaxLengthAccCode)
   Call SetCtrlProperty(cmdSrhAccCode, TabIndex)
   Call SetSmartTextBoxProperty(txtAccName, TabIndex, True)

   Call SetSmartTextBoxProperty(txtExpenseName, TabIndex, True)
   Call SetSmartTextBoxProperty(txtExpBudgetType, TabIndex, True)
   
   Call SetSmartTextBoxProperty(txtRemainAmtBF, TabIndex, True, eCurrency)
   Call SetSmartTextBoxProperty(txtRemainReserveAmt, TabIndex, True, eCurrency) ' NEW ON 20120830
   Call SetSmartTextBoxProperty(txtPayAmt, TabIndex, , eCurrency)
   Call SetSmartTextBoxProperty(txtRemainAmt, TabIndex, True, eCurrency)
   
   Call SetCtrlProperty(cmdAddDetail, TabIndex)
   Call SetCtrlProperty(cmdSaveDetail, TabIndex)
   Call SetCtrlProperty(cmdCancelDetail, TabIndex)
   Call SetCtrlProperty(cmdEditDetail, TabIndex)
   Call SetCtrlProperty(cmdDeleteDetail, TabIndex)
   
   Call SetCtrlProperty(cmdAdd, TabIndex)
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdDelete, TabIndex)
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   cboName.Clone = gCboOfficer
   cboName.LockLevel = cbsOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

'##################################################################
'#                                                                #
'#                 MAIN TRANSACTION BUTTON ZONE                   #
'#                                                                #
'##################################################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   MasterMode = Add
   DetailMode = Initial
   
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
   
   Call ClearHeader
   Call ClearField
   Call ClearDetailField
   
   If (cboBudgetYear.ListCount > 0) Then cboBudgetYear.listindex = 0
   mLock.UnlockUI
   With mskDebitDate
     If .Visible And .Enabled Then .SetFocus
   End With
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MasterMode = Edit Then
      If Not GetData Then GoTo BEFORE_EXIT
      MasterMode = Ready
   ElseIf MasterMode = Add Then
      mFrmSrhDebit = False
      
      MasterMode = Initial
      Call ClearHeader
      Call ClearField
      Call ClearDetailField
   End If

   DetailMode = Initial
   
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
   
   Call FillDetailData
   Call CalculateTotalAmt
   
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

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "หักเงิน"), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT
   
   If Not LookUpAccJournal(True) Then GoTo BEFORE_EXIT
   If Not DeleteToDB Then GoTo BEFORE_EXIT
   
   Call ClearHeader
   Call ClearField
   Call ClearDetailField
   
   MasterMode = Initial
   DetailMode = Initial
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A104"
         frm2.P_DOC_ID = mDebitID
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A1"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   MasterMode = Edit
   DetailMode = Ready
   
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
Dim frm As frmACCS107s
Set frm = New frmACCS107s

   If gUser.ORG_CENTER <> "Y" Then
      frm.P_LOCK_ORG = True
   End If

   frm.Show vbModal

   If frm.P_SELECTED Then
      mDebitID = frm.P_DEBIT_ID
      If Not GetData Then GoTo BEFORE_EXIT
      MasterMode = Ready
      DetailMode = Initial
   End If
   
   Unload frm
   
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
   
   Call FillDetailData
   Call CalculateTotalAmt
   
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

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sBudgetYear As String
Dim sOrgId  As String
Dim sDebitDate As String
Dim sPVID As String
Dim sF128ID As String
Dim sE6F128ID As String
Dim sE10F128ID As String
Dim sE11F128_1_ID As String
Dim sE11F128ID As String
Dim sE11F109ID As String
Dim sDocReqType As String
Dim sReserveID As String
Dim sTotalAmt As String
Dim sDetailCount As String
Dim sREMARK As String

Dim i As Integer
Dim sAccId As String
Dim sExpId As String
Dim sDebitAmt As String
Dim sExpDID As String
Dim sInvNo As String
Dim sInvDate As String
Dim sName As String
Dim sFineAmt As String

InsertData = False

   sBudgetYear = cboBudgetYear.text
   sOrgId = mCOrg.ORG_ID
   sDebitDate = DateDMY2YMD(mskDebitDate.text)
   sDocReqType = mDocReqType
   sDetailCount = mCArray.ItemCount
   
   Select Case mDocReqType
      Case gDOC_REQ_TYPE_A1
         sF128ID = mRefDocID
      Case gDOC_REQ_TYPE_E6
         sE6F128ID = mRefDocID
      Case gDOC_REQ_TYPE_E10
         sE10F128ID = mRefDocID
      Case gDOC_REQ_TYPE_E11
         sE11F128_1_ID = mRefDocID
         sE11F109ID = mRef109ID
         sE11F128ID = mRef128ID
      Case gDOC_REQ_TYPE_PV
         sPVID = mRefDocID
   End Select
   
   sReserveID = mReserveID
   sREMARK = Trim$(txtRemark.text)
   sTotalAmt = UnFormat_Number(txtTotalPayAmt.text)
   
   sInvNo = Trim$(txtInvNo.text)
   sInvDate = DateDMY2YMD(mskDate.text)
   sName = Trim$(cboName.text)
   
   sFineAmt = UnFormat_Number(txtFineAmt.text)
   
   sServiceName = "A1_InsDebitMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_DATE", sDebitDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REF_TYPE", mRefDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PV_ID", sPVID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", sF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E6_F128_ID", sE6F128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E10_F128_ID", sE10F128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E11_F109_ID", sE11F109ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E11_F128_ID", sE11F128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E11_F128_1_ID", sE11F128_1_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_REQ_TYPE", sDocReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RESERVE_ID", sReserveID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOTAL_AMT", sTotalAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOTAL_AMT", sTotalAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DETAIL_COUNT", sDetailCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INV_DOC_NO", sInvNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INV_DOC_DATE", sInvDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_BUDGET_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FINE_AMT", sFineAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", mReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MAP_ACC_CODE", mMapAccCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "HAS_JOURNAL", mHasJournal) Then GoTo BEFORE_EXIT

   For i = 1 To mCArray.ItemCount
      sAccId = mCArray(i, GCOL.C_ACC_ID)
      sExpId = mCArray(i, GCOL.C_EXP_ID)
      sDebitAmt = UnFormat_Number(mCArray(i, GCOL.C_DEBIT_AMT))
      sExpDID = mCArray(i, GCOL.C_EXP_D_ID)
   
      If Not SASDAddVar_Array(gSaSc, lngSin, "ACC_ID", sAccId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_ID", sExpId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "DEBIT_AMT", sDebitAmt, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_D_ID", sExpDID, i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If mHasJournal = "Y" Then Call mCAccJournal.AddVar_InsAcc(lngSin)
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mDebitID = SASDGetValue(gSaSc, lngSout, "DEBIT_ID")

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

'Dim AccIndex As Integer

Dim sPVID As String
Dim sF128ID As String
Dim sOrgId  As String
Dim sREMARK As String
Dim sE6F128ID As String
Dim sTotalAmt As String
Dim sDebitDate As String
Dim sE10F128ID As String
Dim sE11F128_1_ID As String
Dim sE11F128ID As String
Dim sE11F109ID As String
Dim sReserveID As String
Dim sBudgetYear As String
Dim sDocReqType As String

Dim i As Integer
Dim sAccId As String
Dim sExpId As String
Dim sDebitAmt As String
Dim sExpDID As String
Dim sInvNo As String
Dim sInvDate As String
Dim sName As String

Dim sFineAmt As String

UpdateData = False

   sBudgetYear = cboBudgetYear.text
   sOrgId = mCOrg.ORG_ID
   sDebitDate = DateDMY2YMD(mskDebitDate.text)
   sDocReqType = mDocReqType
   
   Select Case mDocReqType
      Case gDOC_REQ_TYPE_A1
         sF128ID = mRefDocID
      Case gDOC_REQ_TYPE_E6
         sE6F128ID = mRefDocID
      Case gDOC_REQ_TYPE_E10
         sE10F128ID = mRefDocID
      Case gDOC_REQ_TYPE_E11
         sE11F128_1_ID = mRefDocID
         sE11F109ID = mRef109ID
         sE11F128ID = mRef128ID
      Case gDOC_REQ_TYPE_PV
         sPVID = mRefDocID
   End Select
   
   sReserveID = mReserveID
   sTotalAmt = UnFormat_Number(txtTotalPayAmt.text)
   sREMARK = Trim$(txtRemark.text)
   
   sInvNo = Trim$(txtInvNo.text)
   sInvDate = DateDMY2YMD(mskDate.text)
   sName = Trim$(cboName.text)
   
   sFineAmt = UnFormat_Number(txtFineAmt.text)
   
   sServiceName = "A1_UpdDebitMoney"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_ID", mDebitID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_DATE", sDebitDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REF_TYPE", mRefDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PV_ID", sPVID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", sF128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E6_F128_ID", sE6F128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E10_F128_ID", sE10F128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E11_F109_ID", sE11F109ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E11_F128_ID", sE11F128ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "E11_F128_1_ID", sE11F128_1_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "DOC_REQ_TYPE", sDocReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RESERVE_ID", sReserveID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOTAL_AMT", sTotalAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", mReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MAP_ACC_CODE", mMapAccCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INV_DOC_NO", sInvNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INV_DOC_DATE", sInvDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DEBIT_BUDGET_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FINE_AMT", sFineAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "HAS_JOURNAL", mHasJournal) Then GoTo BEFORE_EXIT
   
   If mHasJournal = "Y" Then Call mCAccJournal.AddVar_InsAcc(lngSin)
   
   For i = 0 To mCArray.ItemCount
      sAccId = mCArray(i, GCOL.C_ACC_ID)
      sExpId = mCArray(i, GCOL.C_EXP_ID)
      sDebitAmt = UnFormat_Number(mCArray(i, GCOL.C_DEBIT_AMT))
      sExpDID = mCArray(i, GCOL.C_EXP_D_ID)
   
      If Not SASDAddVar_Array(gSaSc, lngSin, "ACC_ID", sAccId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_ID", sExpId, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "DEBIT_AMT", sDebitAmt, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_D_ID", sExpDID, i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function LstPrepairDebitMoney(ByRef pColDrData As Collection, ByRef pColCrData As Collection, ByRef pJournalDesc() As String, ByRef pEfType() As String, Optional ByVal blnCompoundInsJn As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim headerCount As Long
Dim drRowCount As Long
Dim crRowCount As Long
Dim sServiceName As String

Dim inType As String
Dim inDocNo As String
Dim inDocAmt As String
Dim inReserveID As String
Dim inPVID As String
Dim inBudgetType As String
Dim sDrData() As String
Dim sCrData() As String

Dim clsDrData As CgrdArray
Dim clsCrData As CgrdArray

Dim i As Integer
Dim j As Integer

Dim clsPipe As clsPipeData

   LstPrepairDebitMoney = False

   sServiceName = "A1_LstPrepareDebitMoney"
   
   inDocNo = Trim$(txtRefDocNo.text)
   inDocAmt = UnFormat_Number(txtTotalPayAmt.text)
   
   inReserveID = mReserveID
   If optF128.value = True Then
      inType = "F"
   Else
      inPVID = mRefDocID
      inType = "P"
   End If
   
  '13/02/2562
  ' If gUser.ORG_CENTER = "Y" Then
        If optReqType1.value = True Then
             mReqType = "1"
        ElseIf optReqType2.value = True Then
             mReqType = "2"
        End If
'   Else
'        mReqType = "2"
 '  End If
   
   inBudgetType = ""
   Select Case txtExpBudgetType.text
      Case CONST_TEXT_BUDGET_TYPE_I
         inBudgetType = CONST_BUDGET_TYPE_I
      Case CONST_TEXT_BUDGET_TYPE_O
         inBudgetType = CONST_BUDGET_TYPE_O
      Case CONST_TEXT_BUDGET_TYPE_P
         inBudgetType = CONST_BUDGET_TYPE_P
      Case CONST_TEXT_BUDGET_TYPE_H
         inBudgetType = CONST_BUDGET_TYPE_H
      Case CONST_TEXT_BUDGET_TYPE_E
         inBudgetType = CONST_BUDGET_TYPE_E
   End Select

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "TYPE", inType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", inDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_AMT", inDocAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RESERVE_ID", inReserveID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PV_ID", inPVID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", inBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", mReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MAP_ACC_CODE", mMapAccCode) Then GoTo BEFORE_EXIT
   
   If blnCompoundInsJn Then
      If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "C") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "DETAIL_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
      For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSaSc, lngSin, "ACC_ID", mCArray(i, GCOL.C_ACC_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_ID", mCArray(i, GCOL.C_EXP_ID), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "DEBIT_AMT", UnFormat_Number(mCArray(i, GCOL.C_DEBIT_AMT)), i - 1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "EXP_D_ID", mCArray(i, GCOL.C_EXP_D_ID), i - 1) Then GoTo BEFORE_EXIT
      Next i
   Else
      If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   headerCount = val(SASDGetValue(gSaSc, lngSout, "HEADER_COUNT"))
   mMapAccCode = SASDGetValue(gSaSc, lngSout, "MAP_ACC_CODE")

   
   If headerCount = 0 Then LstPrepairDebitMoney = True: GoTo BEFORE_EXIT
   
   Set pColDrData = New Collection
   Set pColCrData = New Collection
   ReDim pJournalDesc(headerCount) As String
   ReDim pEfType(headerCount) As String
   
   For i = 0 To headerCount - 1
      Set clsDrData = New CgrdArray
      Set clsCrData = New CgrdArray
      Call clsDrData.init(2)
      Call clsCrData.init(2)
      
      drRowCount = val(SASDGetValue(gSaSc, lngSout, "DR_ROW_COUNT[" & i & "]"))
      crRowCount = val(SASDGetValue(gSaSc, lngSout, "CR_ROW_COUNT[" & i & "]"))
   
      pJournalDesc(i) = SASDGetValue(gSaSc, lngSout, "JOURNAL_DESC[" & i & "]")
      pEfType(i) = SASDGetValue(gSaSc, lngSout, "EF_TYPE[" & i & "]")
   
      If drRowCount > 0 Then
         Set clsPipe = New clsPipeData
         Call clsPipe.init(gSaSc, ColumnPipe, drRowCount, 2, lngSout)
         Call clsPipe.SetValue(0, "DR_ACC_ID[" & i & "]")
         Call clsPipe.SetValue(1, "DR_JOURNAL_AMT[" & i & "]")
         
         For j = 1 To drRowCount
            ReDim sDrData(2) As String
            sDrData(0) = clsPipe.GetValue(0)
            sDrData(1) = clsPipe.GetValue(1)
   
            clsDrData.Add sDrData
         Next j
      End If
      pColDrData.Add clsDrData
      
      If crRowCount > 0 Then
         Set clsPipe = New clsPipeData
         Call clsPipe.init(gSaSc, ColumnPipe, crRowCount, 2, lngSout)
            If blnCompoundInsJn Then
                Call clsPipe.SetValue(0, "CR_ACC_ID[" & i & "]")
            Else
                Call clsPipe.SetValue(0, "ACC_MAP_CODE[" & i & "]")
            End If
         
         Call clsPipe.SetValue(1, "JOURNAL_AMT[" & i & "]")
         
         For j = 1 To crRowCount
            ReDim sCrData(2) As String
            sCrData(0) = clsPipe.GetValue(0)
            sCrData(1) = clsPipe.GetValue(1)
   
            clsCrData.Add sCrData
         Next j
      End If
      pColCrData.Add clsCrData
   Next i
   
   LstPrepairDebitMoney = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LstPrepairDebitMoney")
   Err.Raise gErrhandler.LastErrNo, "LstPrepairDebitMoney", gErrhandler.LastErrMsg
End Function

Private Function CheckHasJournal(Optional bDelete As Boolean) As Boolean
On Error GoTo ErrHandle
Dim cReserveAmt As Double
Dim cDebitAmt As Double

Dim i As Integer
Dim blnChkCompInsJn As Boolean

    CheckHasJournal = False
    
    cReserveAmt = CDbl(UnFormat_Number(txtTotalReserveAmt.text))
    blnChkCompInsJn = CheckCompInsJournal
    
    For i = 1 To mCArray.ItemCount
        cDebitAmt = cDebitAmt + CDbl(UnFormat_Number(mCArray(i, GCOL.C_DEBIT_AMT)))
    Next i
       
    If blnChkCompInsJn Then
        If (cReserveAmt > Round(cDebitAmt, 2)) And (mF128PayType <> "P") Then
            CheckHasJournal = True
        ElseIf cReserveAmt < Round(cDebitAmt, 2) Then
            Call GetResMsg(0, "จำนวนเงินหักงบประมาณ ต้องไม่มากกว่าจำนวนเงินที่ผูกพันงบประมาณไว้ (จำนวนเงินตามเอกสาร) โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            GoTo BEFORE_EXIT
        End If
        mMapAccCode = "M165"
    Else
        CheckHasJournal = True
    End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookupAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookupAccJournal", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal(Optional bDelete As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sBudgetYear As String
Dim sOrgId As String
Dim sDebitDate As String
Dim sEfType As String
Dim sJournalDesc As String

Dim sAccAmt As String
Dim sAccId As String

Dim AccIndex As Integer

'Dim sMapCode() As String
'Dim sTotalAmt() As String

Dim colDrData As Collection
Dim colCrData As Collection
Dim sArrJournalDesc() As String
Dim sArrEfType() As String
Dim i As Long
Dim blnChkCompInsJn As Boolean
Dim drGArr As CgrdArray
Dim crGArr As CgrdArray

LookUpAccJournal = False
Set mCAccJournal = New clsAccJournal

   blnChkCompInsJn = CheckCompInsJournal
   If Not LstPrepairDebitMoney(colDrData, colCrData, sArrJournalDesc, sArrEfType, blnChkCompInsJn) Then
      GoTo BEFORE_EXIT
   End If

   sBudgetYear = GetBudgetYear(mskDebitDate.text) 'cboBudgetYear.text
   sOrgId = gUser.ORG_ID
   sDebitDate = DateDMY2YMD(mskDebitDate.text)
   
   Call mCAccJournal.Initialize

   If Not colDrData Is Nothing Then
      For i = 1 To colDrData.count
         sJournalDesc = sArrJournalDesc(i - 1)
         sEfType = sArrEfType(i - 1)
      
         Call mCAccJournal.AddHeader(sBudgetYear, sOrgId, sDebitDate, sJournalDesc, sEfType, mJournalId)
         
         If Not blnChkCompInsJn Then
            For AccIndex = 1 To mCArray.ItemCount
               sAccAmt = Trim$(UnFormat_Number(mCArray(AccIndex, GCOL.C_DEBIT_AMT)))
               sAccId = Trim$(mCArray(AccIndex, GCOL.C_ACC_ID))
            
               Call mCAccJournal.AddJrDetail("D", sAccAmt, sAccId, "", "", "")
            Next AccIndex
         Else
            Set drGArr = colDrData.Item(i)
            
            For AccIndex = 1 To drGArr.ItemCount
               sAccId = Trim$(drGArr(AccIndex, 0))
               sAccAmt = Trim$(UnFormat_Number(drGArr(AccIndex, 1)))
            
               Call mCAccJournal.AddJrDetail("D", sAccAmt, sAccId, "", "", "")
            Next AccIndex
         End If
         
         Set crGArr = colCrData.Item(i)
         For AccIndex = 1 To crGArr.ItemCount
            sAccId = Trim$(crGArr(AccIndex, 0))
            sAccAmt = Trim$(UnFormat_Number(crGArr(AccIndex, 1)))
            If blnChkCompInsJn Then
                Call mCAccJournal.AddJrDetail("C", sAccAmt, sAccId, "", "", "")
            Else
                Call mCAccJournal.AddJrDetail("C", sAccAmt, "", sAccId, "", "")
            End If
         Next AccIndex
      Next i
      
   Else
      Call mCAccJournal.AddHeader(sBudgetYear, sOrgId, sDebitDate, sJournalDesc, sEfType, mJournalId)
      
      For AccIndex = 1 To mCArray.ItemCount
         sAccAmt = Trim$(UnFormat_Number(mCArray(AccIndex, GCOL.C_DEBIT_AMT)))
         sAccId = Trim$(mCArray(AccIndex, GCOL.C_ACC_ID))
      
         Call mCAccJournal.AddJrDetail("D", sAccAmt, sAccId, "", "", "")
      Next AccIndex
   End If
   
   If Not bDelete Then
      If Not colDrData Is Nothing Then
         For i = 1 To UBound(sArrEfType)
            If sArrEfType(i - 1) = "" Then
               Exit For
            End If
         Next i
         
         If i >= UBound(sArrEfType) Then
            If mPVType <> "1" Then
               If Not mCAccJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If

   LookUpAccJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookupAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookupAccJournal", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim bStartTimer As Double, bEndTimer As Double
   bStartTimer = Timer
   
   If DetailMode = Add Then
      DetailMode = Ready
      Call FillDetailData
      Call SetDetailMode(DetailMode)
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If CheckHasJournal Then
        If Not LookUpAccJournal Then GoTo BEFORE_EXIT
        mHasJournal = "Y"
   Else
        mHasJournal = "N"
   End If
   
   Select Case MasterMode
      Case Add
         If Not InsertData Then GoTo BEFORE_EXIT
         mFrmSrhDebit = False
      Case Edit
         If Not UpdateData Then GoTo BEFORE_EXIT
   End Select
      
   If Not GetData Then GoTo BEFORE_EXIT
   Call FillDetailData
               
   MasterMode = Ready
   DetailMode = Initial
   
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
   
   bEndTimer = Timer
   
   Debug.Print "StarTimer = " & bStartTimer
   Debug.Print "EndTimer = " & bEndTimer
   Debug.Print "delta = " & Format_Number(bEndTimer - bStartTimer); " (s)"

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

Private Function AskChageBudgetYear() As Boolean
On Error GoTo ErrHandle

   If Not MsgBox("ข้อมูลรายการ " & TITLE_NAME & " จะถูกล้าง" & _
                  vbNewLine & _
                  "ต้องการแก้ไขปีงบประมาณหรือไม่", _
                  vbYesNo + vbQuestion + vbDefaultButton2, _
                  MSG_TITLE_QUESTION) = vbNo Then
      AskChageBudgetYear = False
   Else
      AskChageBudgetYear = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AskClearField")
   Err.Raise gErrhandler.LastErrNo, "AskClearField", gErrhandler.LastErrMsg
End Function

Private Sub OnCboBudetYearClick()
On Error GoTo ErrHandle

   If cboBudgetYear.text = mCurrentBudgetYear Then
      GoTo BEFORE_EXIT
   End If
   
   mCurrentBudgetYear = cboBudgetYear.text
   
   If AskChageBudgetYear Then
      If mCurrentBudgetYear <> "" Then
          cboBudgetYear.text = mCurrentBudgetYear
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtRefDocNo.text = ""
   txtDocAmt.text = ""
   txtF101No.text = ""
   
   mRefDocDate = ""
   mRefDocID = ""
   mRefDocNo = ""
   mRefDocType = ""
   mReserveID = ""
   
   mCArray.Clear
   mCGridEX.Rebind
   
   Call CalculateTotalAmt
   
   DetailMode = Initial
   Call ClearDetailField
   Call SetDetailMode(DetailMode)
   
   mCurrentBudgetYear = cboBudgetYear.text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboBudetYearClick")
   Err.Raise gErrhandler.LastErrNo, "OnCboBudetYearClick", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCboBudetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCboBudetYearClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                      DETAIL BUTTON ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   DetailMode = Add
   Call SetDetailMode(DetailMode)
   Call ClearDetailField
   
   If txtAccCode.Visible And txtAccCode.Enabled Then
      txtAccCode.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData_Detail() As Boolean
On Error GoTo ErrHandle

   ValidateData_Detail = False

   If txtAccCode.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
         txtAccCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not ChkDupGridData(mCArray, txtAccCode.text, grdData.ItemCount + 1, GCOL.C_ACC_CODE) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รหัสบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPayAmt.Visible = True And txtPayAmt.Enabled = True Then
         txtPayAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount > 0 Then
      If ChkDupGridData(mCArray, txtExpBudgetType.text, grdData.ItemCount + 1, GCOL.C_EXP_BUDGET_TYPE) Then
         Call GetResMsg(0, "ประเภทงบประมาณที่เลือก ต้องเป็นประเภทเดียวกัน", "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtAccCode.Visible = True And txtAccCode.Enabled = True Then
            txtAccCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If UnFormat_Number(txtPayAmt.text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With txtPayAmt
        If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If

   ValidateData_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Detail", gErrhandler.LastErrMsg
End Function

Private Function InsertData_Detail() As Boolean
On Error GoTo ErrHandle

   Dim pData(GCOL.C_COUNT) As String

   pData(GCOL.C_ACC_ID) = txtAccCode.tag
   pData(GCOL.C_ACC_CODE) = txtAccCode.text
   
   pData(GCOL.C_ACC_NAME) = txtAccName.text
   
   pData(GCOL.C_RESERVE_AMT) = txtReserveAmt.text
   pData(GCOL.C_DEBIT_AMT) = txtPayAmt.text
   pData(GCOL.C_DIFF_AMT) = txtDiffAmt.text
   
   pData(GCOL.C_EXP_ID) = mTempPvExpID
   pData(GCOL.C_EXP_D_ID) = mTempPvExpDID
   
   pData(GCOL.C_EXP_BUDGET_TYPE) = txtExpBudgetType.text

   mCArray.Add pData
   
   mTempPvExpDID = ""
   mTempPvExpID = ""

   InsertData_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData_Detail")
   Err.Raise gErrhandler.LastErrNo, "InsertData_Detail", gErrhandler.LastErrMsg
End Function

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData_Detail Then GoTo BEFORE_EXIT
   If Not InsertData_Detail Then GoTo BEFORE_EXIT

   mCGridEX.Rebind
   
   Call CalculateTotalAmt
   Call ClearDetailField
   
   mLock.UnlockUI
   With txtAccCode
     If .Visible And .Enabled Then .SetFocus
   End With

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.ItemCount > 0 Then
      DetailMode = Ready
   Else
      Call ClearDetailField
      DetailMode = Initial
   End If
   
   Call FillDetailData
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)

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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดการหักเงิน"), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT

   If Not (grdData.row <= 0) And Not (grdData.row > grdData.ItemCount) Then
      mCArray.Remove (grdData.row)
   End If

   mCGridEX.Rebind

   If grdData.ItemCount = 0 Then
      DetailMode = Initial
      Call ClearDetailField
   Else
      DetailMode = Ready
   End If
   
   Call CalculateTotalAmt
   Call SetDetailMode(DetailMode)
   
   mLock.UnlockUI
   If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
      cmdAddDetail.SetFocus
   ElseIf cmdEditDetail.Visible And cmdEditDetail.Enabled Then
      cmdEditDetail.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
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

   Call FillDetail
   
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

Private Sub FillDetailData()
On Error GoTo ErrHandle
   
   Dim sAccId As String
   Dim sExpId As String
   Dim sRetMoney As String
   Dim sRemReserveAmt As String
   Dim sDiffAmt As String

   If mCArray(grdData.row, GCOL.C_ACC_ID) = "" Then GoTo BEFORE_EXIT

   txtAccCode.text = mCArray(grdData.row, GCOL.C_ACC_CODE)
   txtAccName.text = mCArray(grdData.row, GCOL.C_ACC_NAME)
   txtPayAmt.text = mCArray(grdData.row, GCOL.C_DEBIT_AMT)
   txtReserveAmt.text = mCArray(grdData.row, GCOL.C_RESERVE_AMT)
   sAccId = mCArray(grdData.row, GCOL.C_ACC_ID)
   sExpId = mCArray(grdData.row, GCOL.C_EXP_ID)
   sRemReserveAmt = mCArray(grdData.row, GCOL.C_REMAIN_RESERVE_AMT)
   sDiffAmt = mCArray(grdData.row, GCOL.C_DIFF_AMT)
   
   txtAccCode.tag = sAccId
   
   If Not GetAmtMoney_By_ACC(sAccId, , sRetMoney, sExpId) Then GoTo BEFORE_EXIT
   
   Select Case mRefDocType
      Case gREF_DOC_TYPE_PV
         If Not mDebitID = "" Then
            txtRemainAmt.text = Format_Number(sRetMoney)
            txtRemainAmtBF.text = Format_Number(val(UnFormat_Number(txtRemainAmt.text)) + val(UnFormat_Number(txtPayAmt.text)))
         Else
            txtRemainAmtBF.text = Format_Number(val(UnFormat_Number(sRetMoney)) + val(UnFormat_Number(txtReserveAmt.text)))
            txtRemainAmt.text = Format_Number(val(UnFormat_Number(sRetMoney)) - val(UnFormat_Number(txtPayAmt.text)))
         End If
         
         If mBlnPvTypeReserve Then
            txtDiffAmt.text = Format_Number(val(UnFormat_Number(txtReserveAmt.text)) - val(UnFormat_Number(txtPayAmt.text)))
         End If
      Case gREF_DOC_TYPE_F128
         If Not mDebitID = "" Then
            txtRemainAmt.text = Format_Number(sRetMoney)
            txtRemainAmtBF.text = Format_Number(val(UnFormat_Number(txtRemainAmt.text)) + val(UnFormat_Number(txtPayAmt.text)))
         Else
            txtRemainAmtBF.text = Format_Number(val(UnFormat_Number(sRetMoney)) + val(UnFormat_Number(txtReserveAmt.text)))
            txtRemainAmt.text = Format_Number(val(UnFormat_Number(sRetMoney)) - val(UnFormat_Number(txtPayAmt.text)))
         End If
                                            
         txtDiffAmt.text = sDiffAmt
         'Format_Number (Val(UnFormat_Number(txtReserveAmt.text)) - Val(UnFormat_Number(txtPayAmt.text)))
         txtRemainReserveAmt.text = sRemReserveAmt
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetailData")
   Err.Raise gErrhandler.LastErrNo, "FillDetailData", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle
Dim TempGrdRow As Integer

   TempGrdRow = grdData.row
   
   mCArray(grdData.row, GCOL.C_ACC_ID) = txtAccCode.tag
   mCArray(grdData.row, GCOL.C_ACC_CODE) = txtAccCode.text
   mCArray(grdData.row, GCOL.C_ACC_NAME) = txtAccName.text
   mCArray(grdData.row, GCOL.C_DEBIT_AMT) = Format_Number(txtPayAmt.text)
   mCArray(grdData.row, GCOL.C_DIFF_AMT) = txtDiffAmt.text
   
   mCGridEX.Rebind
   
   Call CalculateTotalAmt
   grdData.row = TempGrdRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub



'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillDetailData
   
   mLock.UnlockUI
   With txtPayAmt
     If .Visible And .Enabled Then .SetFocus
   End With
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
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

Private Sub mskDebitDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDebitDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDebitDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optReqType1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If optReqType1.value = True Then
        mReqType = "1"
        optReqType2.value = False
   End If
   mMapAccCode = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optReqType1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optReqType2_Click()
  On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If optReqType2.value = True Then
        mReqType = "2"
        optReqType1.value = False
   End If
mMapAccCode = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optReqType2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtExpBudgetType.text = ""
   txtExpenseName.text = ""

   txtAccCode.tag = ""
   txtAccName.text = ""
   txtRemainAmtBF.text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Keypress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRetMoney As String

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If txtAccCode.text = "" Then GoTo BEFORE_EXIT
   
   If Not GetAmtMoney_By_ACC(, txtAccCode.text, sRetMoney, , True) Then
      Call ClearDetailField
      GoTo BEFORE_EXIT
   End If
   
   txtRemainAmtBF.text = Format_Number(val(UnFormat_Number(sRetMoney)) + val(UnFormat_Number(txtReserveAmt.text)))
   
   mLock.UnlockUI
   If txtPayAmt.Visible And txtPayAmt.Enabled Then
      txtPayAmt.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtRefDocNo.text = "" Then GoTo BEFORE_EXIT

   txtDocAmt.text = ""
   txtF101No.text = ""
   
   mCArray.Clear
   mCGridEX.Rebind
   
   DetailMode = Initial
   
   Call Invoke_RefDocNoChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayAmt_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtPayAmt.text = "" And txtRemainAmtBF.text = "" Then txtDiffAmt.text = "": txtRemainAmt.text = "": GoTo BEFORE_EXIT
      
   If optF128.value Then
      If mF128PayType = CONST_PAY_TYPE_P And mF128PayPeriodNo = "" Then
         txtDiffAmt.text = ""
      Else
         txtDiffAmt.text = Format_Number(val(UnFormat_Number(txtReserveAmt.text)) - val(UnFormat_Number(txtPayAmt.text)))
      End If
   ElseIf optPV.value Then
      If mBlnPvTypeReserve Then
         txtDiffAmt.text = Format_Number(val(UnFormat_Number(txtReserveAmt.text)) - val(UnFormat_Number(txtPayAmt.text)))
      Else
         txtRemainAmt.text = Format_Number(val(UnFormat_Number(txtRemainAmtBF.text)) - val(UnFormat_Number(txtReserveAmt.text)) - val(UnFormat_Number(txtPayAmt.text)))
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPayAmt_Change")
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
   
   Call ClickCalendar(mskDebitDate)
   
   mLock.UnlockUI
   With mskDebitDate
     If .Visible And .Enabled Then .SetFocus
   End With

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

Private Sub cmdFindOrg_Click()
On Error GoTo ErrHandle

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg, IIf(gUser.ORG_CENTER = FLAG_Y, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCOrg = New clsOrg

   txtOrgName.text = ""
   
   txtRefDocNo.text = ""
   txtDocAmt.text = ""
   txtF101No.text = ""
   
   mRefDocID = ""
   mRefDocNo = ""
   mRefDocDate = ""
   mRefDocType = ""
   mDocReqType = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(mCOrg, mskOrgCode, IIf(gUser.IsOrgCenter, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then
      mskOrgCode.text = gConstOrgAddressFormat
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName.text = mCOrg.Org_Name

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdNewF128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not CheckScreenPermission(gA1_FORM_F128_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
      GoTo BEFORE_EXIT
   End If
   
   Dim frmF128 As frmACCS106
   Set frmF128 = New frmACCS106

   frmF128.P_FROM_DEBIT = True
   frmF128.P_FORM_DEBIT_MONEY = Me
   
   Call Openform_Child(frmF128, frmMain.hWnd, True)
      
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNewF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhAccCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRetMoney As String
   Dim frm As frmACCS522
   Set frm = New frmACCS522
   
   frm.BUDGET_YEAR = cboBudgetYear.text
   frm.gSRH_FLAG = gUser.ORG_CENTER
   
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      txtAccCode.text = frm.gAcc_code
      txtAccCode.tag = frm.gAcc_id
      txtAccName.text = frm.gAcc_name
      
      If Not GetAmtMoney_By_ACC(frm.gAcc_id, , sRetMoney, , True) Then
         Call ClearDetailField
         GoTo BEFORE_EXIT
      End If
      
      txtRemainAmtBF.text = Format_Number(val(UnFormat_Number(sRetMoney)) + val(UnFormat_Number(txtReserveAmt.text)))
      
      mLock.UnlockUI
      If txtAccCode.Enabled Then txtAccCode.SetFocus
   End If
   
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSrhAccCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindRefDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If optPV.value Then
      Dim frm141 As frmACCS141
      Set frm141 = New frmACCS141
      
      If gUser.ORG_CENTER <> "Y" Then
         frm141.P_LOCK_ORG = True
      End If
      
      frm141.P_ORG_CODE = mskOrgCode.text
      frm141.P_BUDGET_YEAR = cboBudgetYear.text
      frm141.Show vbModal
      
      If frm141.P_SELECTED Then
         mskOrgCode.text = frm141.P_ORG_CODE
         If Not GetOrg_Acc(mCOrg, mskOrgCode, IIf(gUser.IsOrgCenter, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then GoTo BEFORE_EXIT
         txtOrgName.text = mCOrg.Org_Name
         
         mRefDocID = frm141.P_DOC_ID
         mRefDocNo = frm141.P_DOC_NO
         mRefDocDate = frm141.P_DOC_DATE
         mRefDocType = frm141.P_DOC_TYPE
         mDocReqType = frm141.P_DOC_REQ_TYPE
         mPVType = frm141.P_PV_TYPE
         mReserveID = frm141.P_RESERVE_ID
         mOrgCenterFlag = frm141.P_ORG_CENTER_FLAG
         mPayType = frm141.P_PAY_TYPE
         mMapAccCode = ""
         txtRefDocNo.text = mRefDocNo
         txtDocAmt.text = Format_Number(frm141.P_DOC_AMT, , , True)

         If mBlnPvTypeReserve Then
            If mReserveID <> "" Then
               If Not GetReserveMoney(mReserveID) Then
                  GoTo BEFORE_EXIT
               Else
                  DetailMode = Ready
                  Call SetDetailMode(DetailMode)
                  
                  cmdNewF128.Enabled = False
                  
                  Call CalculateTotalAmt
                  Call FillDetailData
               End If
            End If
         Else
            mCArray.Clear
            mCGridEX.Rebind
            
            Call ClearDetailField
         End If
      End If

      Unload frm141
      
      If Not frm141 Is Nothing Then Set frm141 = Nothing
   Else
      Dim Frm140 As frmACCS140
      Set Frm140 = New frmACCS140
      
      If gUser.ORG_CENTER <> "Y" Then
         Frm140.P_LOCK_ORG = True
      End If
      
      Frm140.P_ORG_CODE = mskOrgCode.text
      Frm140.P_BUDGET_YEAR = cboBudgetYear.text
      Frm140.Show vbModal
      
      If Frm140.P_DIALOG_RESULT = vbOK Then
         Me.P_REF_DOC_DATA = Frm140.P_DEBIT_REF_DOC
      
         mF128PayPeriodNo = mRefDocData.PAY_PERIOD_NO
         mF128PayType = mRefDocData.PAY_TYPE
         mDocReqType = mRefDocData.DOC_REQ_TYPE
         mMapAccCode = ""
         Call SetControlUI(gREF_DOC_TYPE_F128)
      
         mskOrgCode.text = mRefDocData.Org_Code
         If Not GetOrg_Acc(mCOrg, mskOrgCode, IIf(gUser.IsOrgCenter, ONLY_CENTER_ORG, ONLY_NOT_CENTER_ORG)) Then
            GoTo BEFORE_EXIT
         End If
         txtOrgName.text = mCOrg.Org_Name
         
         mPVType = ""
         
         txtRefDocNo.text = mRefDocData.REF_DOC_NO
         txtDocAmt.text = Format_Number(mRefDocData.REF_DOC_AMT, , , True)
         
         txtPayPeriodNo.text = mF128PayPeriodNo
         
         If Not mDocReqType = gDOC_REQ_TYPE_E11 Then
            Dim d1 As Double: d1 = val(UnFormat_Number(txtDocAmt.text))
            Dim d2 As Double: d2 = val(mRefDocData.PAY_TYPE_P_AMT)
            txtPayTypePAmt.text = Format_Number(d1 - d2)
         Else
            txtPayTypePAmt.text = Format_Number(mRefDocData.F128_1_PAY_AMT)
         End If
            
         '********************************************
         If mReserveID <> "" Then
            If Not GetReserveMoney(mReserveID) Then
               GoTo BEFORE_EXIT
            Else
               DetailMode = Ready
               Call SetDetailMode(DetailMode)
               
               cmdNewF128.Enabled = False
               
               Call CalculateTotalAmt
               Call FillDetailData
            End If
         End If
         '********************************************

      End If
      
      Unload Frm140
      Set Frm140 = Nothing
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSrhDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPV_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mRefDocType = gREF_DOC_TYPE_PV Then GoTo BEFORE_EXIT

   If MsgBox("ต้องการเปลี่ยนประเภทเอกสาร ใช่หรือไม่", _
               vbYesNo + vbQuestion + vbDefaultButton2, _
               MSG_TITLE_QUESTION) = vbNo Then
      If optPV.value = True Then
         optF128.value = True
      End If
      GoTo BEFORE_EXIT
   End If
      
   Call ClearField
   Call ClearDetailField
   Call SetControlUI(gREF_DOC_TYPE_PV)
   
   mRefDocType = gREF_DOC_TYPE_PV
   DetailMode = Initial
   Call SetDetailMode(DetailMode)
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPV_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetControlUI(DocType As String)
On Error GoTo ErrHandle
'Dim ColWidth As Long

   Call initGrid(DocType)
   
   Select Case (DocType)
      Case gREF_DOC_TYPE_PV
         optF128.value = False
         optPV.value = True

         
         lblDocType.Caption = "เลขที่ใบสำคัญจ่าย"
         txtRefDocNo.text = ""
         
         txtDocAmt.Enabled = False
         txtDocAmt.text = ""
         
         lblF101No.Visible = False
         txtF101No.Visible = False
         txtF101No.text = ""
         
         lblInvNo.ForeColor = &H0&
         lblInvDate.ForeColor = &H0&
         
         cmdNewF128.Enabled = False
         
         'NEW IN 2012-08-31
         txtPayPeriodNo.Visible = False
         lblPayPeriodNo.Visible = False
         
         txtPayTypePAmt.Visible = False
         lblPayTypePAmt.Visible = False
         
         lblFineAmt.Visible = False
         txtFineAmt.Visible = False
         
         ' Below Grid
         lblExpPayPeriodRemainAmt.Visible = False
         txtRemainReserveAmt.Visible = False
         
      
         'Below Grid Control
         If mBlnPvTypeReserve Then
            txtTotalReserveAmt.Visible = True
            txtTotalDiffAmt.Visible = True
            
            txtTotalDiffAmt.Width = grdData.Columns(GCOL.C_DIFF_AMT + 1).Width - TEXTBOX_MARGIN_LV1
            txtTotalReserveAmt.Width = grdData.Columns(GCOL.C_RESERVE_AMT + 1).Width - TEXTBOX_MARGIN_LV1
            txtTotalPayAmt.Width = grdData.Columns(GCOL.C_DEBIT_AMT + 1).Width - TEXTBOX_MARGIN_LV1
            
            txtTotalDiffAmt.Left = grdData.Width - txtTotalDiffAmt.Width + 100
            txtTotalPayAmt.Left = txtTotalDiffAmt.Left - txtTotalPayAmt.Width - TEXTBOX_MARGIN_LV1
            txtTotalReserveAmt.Left = txtTotalPayAmt.Left - txtTotalReserveAmt.Width - TEXTBOX_MARGIN_LV1
            
            lblTotal.Left = txtTotalReserveAmt.Left - lblTotal.Width - TEXTBOX_MARGIN_LV2
   
            'Detail Control
            lblReserveAmt.Visible = True
            txtReserveAmt.Visible = True
            
            lblDiffAmt.Visible = True
            txtDiffAmt.Visible = True
         
            txtPayAmt.Left = txtRemainReserveAmt.Left 'Original Position Move Back
            lblPayAmt.Left = txtPayAmt.Left - lblPayAmt.Width - TEXTBOX_MARGIN_LV2
            
            cmdAddDetail.Visible = False
            cmdDeleteDetail.Visible = False
         Else
            txtTotalReserveAmt.Visible = False
            txtTotalDiffAmt.Visible = False
   
            txtTotalPayAmt.Width = grdData.Columns(GCOL.C_DEBIT_AMT + 1).Width - TEXTBOX_MARGIN_LV1
            txtTotalPayAmt.Left = grdData.Width - txtTotalPayAmt.Width + 100
                       
            lblTotal.Left = txtTotalPayAmt.Left - lblTotal.Width - TEXTBOX_MARGIN_LV2
   
            'Detail Control
            lblReserveAmt.Visible = False
            txtReserveAmt.Visible = False
   
            lblDiffAmt.Visible = False
            txtDiffAmt.Visible = False
         
            txtPayAmt.Left = txtReserveAmt.Left
            lblPayAmt.Left = txtPayAmt.Left - lblPayAmt.Width - TEXTBOX_MARGIN_LV2
   
            cmdAddDetail.Visible = True
            cmdDeleteDetail.Visible = True
         End If
      Case gREF_DOC_TYPE_F128

         optPV.value = False
         optF128.value = True
         
         lblDocType.Caption = "เลขที่ พ.1-28"
         txtRefDocNo.text = ""
         
         txtDocAmt.Enabled = False
         txtDocAmt.text = ""
         
         If mF128PayType = CONST_PAY_TYPE_P Then
            txtPayPeriodNo.Visible = True
            lblPayPeriodNo.Visible = True
            
            txtPayTypePAmt.Visible = True
            lblPayTypePAmt.Visible = True
            
            If mDocReqType = gDOC_REQ_TYPE_E11 Then
               lblFineAmt.Visible = False
               txtFineAmt.Visible = False
               
               lblPayTypePAmt.Caption = "จำนวนเงินที่ตรวจรับ"
            Else
               lblFineAmt.Visible = True
               txtFineAmt.Visible = True
               
               lblPayTypePAmt.Caption = "จำนวนเงินค้างจ่าย"
            End If
            
            ' Below Grid
            lblExpPayPeriodRemainAmt.Visible = False
            txtRemainReserveAmt.Visible = False
            
         Else
            txtPayPeriodNo.Visible = False
            lblPayPeriodNo.Visible = False
                           
            If mDocReqType = gDOC_REQ_TYPE_E11 Then
               lblPayTypePAmt.Visible = True
               lblPayTypePAmt.Caption = "จำนวนเงินที่ตรวจรับ"
               txtPayTypePAmt.Visible = True
            Else
               lblPayTypePAmt.Visible = False
               txtPayTypePAmt.Visible = False
            End If
         
            lblFineAmt.Visible = False
            txtFineAmt.Visible = False
            
            ' Below Grid
            lblExpPayPeriodRemainAmt.Visible = False
            txtRemainReserveAmt.Visible = False
         End If
         
         lblF101No.Visible = True
         txtF101No.Visible = True
         txtF101No.text = ""
         lblInvNo.ForeColor = &HFF0000
         lblInvDate.ForeColor = &HFF0000
         
         If Not MasterMode = (Ready Or Initial) Then cmdNewF128.Enabled = True
      
         'Below Grid Control
         txtTotalReserveAmt.Visible = True
         txtTotalDiffAmt.Visible = True
         
         txtTotalDiffAmt.Width = grdData.Columns(GCOL.C_DIFF_AMT + 1).Width - TEXTBOX_MARGIN_LV1
         txtTotalReserveAmt.Width = grdData.Columns(GCOL.C_RESERVE_AMT + 1).Width - TEXTBOX_MARGIN_LV1
         txtTotalPayAmt.Width = grdData.Columns(GCOL.C_DEBIT_AMT + 1).Width - TEXTBOX_MARGIN_LV1
         
         txtTotalDiffAmt.Left = grdData.Width - txtTotalDiffAmt.Width + 100
         txtTotalPayAmt.Left = txtTotalDiffAmt.Left - txtTotalPayAmt.Width - TEXTBOX_MARGIN_LV1
         txtTotalReserveAmt.Left = txtTotalPayAmt.Left - txtTotalReserveAmt.Width - TEXTBOX_MARGIN_LV1
         
         lblTotal.Left = txtTotalReserveAmt.Left - lblTotal.Width - TEXTBOX_MARGIN_LV2

         'Detail Control
         lblReserveAmt.Visible = True
         txtReserveAmt.Visible = True
         
         lblDiffAmt.Visible = True
         txtDiffAmt.Visible = True
      
         txtPayAmt.Left = txtRemainReserveAmt.Left 'Original Position Move Back
         lblPayAmt.Left = txtPayAmt.Left - lblPayAmt.Width - TEXTBOX_MARGIN_LV2
         
         cmdAddDetail.Visible = False
         cmdDeleteDetail.Visible = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMainUI")
   Err.Raise gErrhandler.LastErrNo, "SetMainUI", gErrhandler.LastErrMsg
End Sub

Private Sub optF128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mRefDocType = gREF_DOC_TYPE_F128 Then GoTo BEFORE_EXIT
      
   If MsgBox("ต้องการเปลี่ยนประเภทเอกสาร ใช่หรือไม่", _
               vbYesNo + vbQuestion + vbDefaultButton2, _
               MSG_TITLE_QUESTION) = vbNo _
               Then
      optPV.value = True
      GoTo BEFORE_EXIT
   End If
   
   Call ClearField
   Call ClearDetailField
   Call SetControlUI(gREF_DOC_TYPE_F128)
   
   mRefDocType = gREF_DOC_TYPE_F128
   DetailMode = Initial
   Call SetDetailMode(DetailMode)
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call Me.Refresh

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MakeButtonInvisibled()
On Error GoTo ErrHandle

   cmdAdd.Visible = False
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MakeButtonInvisibled")
   Err.Raise gErrhandler.LastErrNo, "MakeButtonInvisibled", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lngOrgType As Long
   Dim blnRetLoadBudgetYear As Boolean

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg

   Me.tag = SCREEN_ID

   '########### PERMISSION SETTING ZONE ###########
   
   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   
   mBlnPvTypeReserve = True
   
   Call InitForm_Style(Me, True, True)
   Call InitCtrlProperty
   
   MasterMode = Initial
   DetailMode = Initial
   Call SetMode(Me, MasterMode)
   Call SetLocalMode(MasterMode)
   Call SetDetailMode(DetailMode)
         
   lngOrgType = IIf(gUser.ORG_CENTER = "Y", B_CENTER_BUDGET, B_BRANCH_BUDGET)
   blnRetLoadBudgetYear = LoadDataCBO_BudgetYear(cboBudgetYear, lngOrgType, gUser.ORG_ID)
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
      mCurrentBudgetYear = cboBudgetYear.text
   End If
   
   If Not blnRetLoadBudgetYear Or mRefDocType = "" Then
      If Not blnRetLoadBudgetYear Then MakeButtonInvisibled
      
      mRefDocType = gREF_DOC_TYPE_PV
      optPV.value = True
      Call SetControlUI(gREF_DOC_TYPE_PV)
      Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mCOrg)
      
      GoTo BEFORE_EXIT
   End If
   
   cmdNewF128.Enabled = False
   Call SetDefaultUserOrg(mskOrgCode, txtOrgName, mCOrg)
   
   If gUser.ORG_CENTER = "N" Then
        optReqType2.value = True
   Else
        optReqType1.value = True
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCOrg = Nothing
   Set frmACCS107 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub txtRemainAmtBF_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If txtPayAmt.text = "" And txtRemainAmtBF.text = "" Then txtDiffAmt.text = "": txtRemainAmt.text = "": GoTo BEFORE_EXIT
      
   If optF128.value Then
      txtDiffAmt.text = Format_Number(val(UnFormat_Number(txtReserveAmt.text)) - val(UnFormat_Number(txtPayAmt.text)))
   ElseIf optPV.value Then
      If mBlnPvTypeReserve Then
         txtDiffAmt.text = Format_Number(val(UnFormat_Number(txtReserveAmt.text)) - val(UnFormat_Number(txtPayAmt.text)))
      Else
         txtRemainAmt.text = Format_Number(val(UnFormat_Number(txtRemainAmtBF.text)) - val(UnFormat_Number(txtReserveAmt.text)) - val(UnFormat_Number(txtPayAmt.text)))
      End If
   End If

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemainAmtBF_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CheckCompInsJournal() As Boolean
On Error GoTo ErrHandle
   Dim i  As Long
   Dim compoundFlag As String
   
   CheckCompInsJournal = False
   
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         For i = 1 To mCArray.ItemCount
            If mCArray(grdData.row, GCOL.C_COMP_INS_JOURNAL) = "Y" Then
               Exit For
            End If
         Next i
         
         If i <= mCArray.ItemCount Then
            CheckCompInsJournal = True
         End If
      End If
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckCompInsJournal")
   Err.Raise gErrhandler.LastErrNo, "CheckCompInsJournal", gErrhandler.LastErrMsg
End Function

Private Sub EnableFormHeader(Optional ByVal pEnable As Boolean = False)
On Error GoTo ErrHandle
   
   cboBudgetYear.Enabled = pEnable
   mskOrgCode.Enabled = pEnable
   cmdFindOrg.Enabled = pEnable
   optPV.Enabled = pEnable
   optF128.Enabled = pEnable
   cmdFindRefDocNo.Enabled = pEnable
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableFormHeader")
   Err.Raise gErrhandler.LastErrNo, "DisableFormHeader", gErrhandler.LastErrMsg
End Sub
