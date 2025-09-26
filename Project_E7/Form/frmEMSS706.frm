VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS706 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7365
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7365
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEditBalForward 
      Caption         =   "แก้ไขยอดยกมา"
      Height          =   300
      Left            =   4680
      TabIndex        =   14
      Top             =   6720
      Width           =   1400
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   3540
      TabIndex        =   13
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   17
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "สรุป"
      Height          =   300
      Left            =   120
      TabIndex        =   10
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExcept 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   1260
      TabIndex        =   11
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9330
      TabIndex        =   15
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   2400
      TabIndex        =   12
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   19
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   60
         TabIndex        =   28
         Top             =   6240
         Width           =   11385
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3420
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6300
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9360
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   0
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5580
            TabIndex        =   35
            Top             =   45
            Width           =   735
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8400
            TabIndex        =   34
            Top             =   45
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   33
            Top             =   45
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   180
            TabIndex        =   32
            Top             =   45
            Width           =   555
         End
      End
      Begin VB.ComboBox cboPeriod 
         Height          =   315
         Left            =   5580
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   300
         Width           =   600
      End
      Begin EMS.SmartTextBox txtBGYear 
         Height          =   315
         Left            =   3060
         TabIndex        =   0
         Top             =   300
         Width           =   510
         _ExtentX        =   900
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
      Begin EMS.SmartTextBox txtOrgDesc 
         Height          =   315
         Left            =   3840
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   675
         Width           =   4860
         _ExtentX        =   8573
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   3060
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   675
         Width           =   735
         _ExtentX        =   1296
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
      Begin GridEX20.GridEX grdData 
         Height          =   4185
         Left            =   120
         TabIndex        =   3
         Top             =   1080
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   7382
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
         ColumnsCount    =   13
         Column(1)       =   "frmEMSS706.frx":0000
         Column(2)       =   "frmEMSS706.frx":0168
         Column(3)       =   "frmEMSS706.frx":0298
         Column(4)       =   "frmEMSS706.frx":0398
         Column(5)       =   "frmEMSS706.frx":04C4
         Column(6)       =   "frmEMSS706.frx":060C
         Column(7)       =   "frmEMSS706.frx":0764
         Column(8)       =   "frmEMSS706.frx":08B8
         Column(9)       =   "frmEMSS706.frx":0A08
         Column(10)      =   "frmEMSS706.frx":0B58
         Column(11)      =   "frmEMSS706.frx":0CA8
         Column(12)      =   "frmEMSS706.frx":0DF8
         Column(13)      =   "frmEMSS706.frx":0F10
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS706.frx":1044
         FormatStyle(2)  =   "frmEMSS706.frx":11A0
         FormatStyle(3)  =   "frmEMSS706.frx":1250
         FormatStyle(4)  =   "frmEMSS706.frx":1304
         FormatStyle(5)  =   "frmEMSS706.frx":13DC
         FormatStyle(6)  =   "frmEMSS706.frx":1494
         ImageCount      =   0
         PrinterProperties=   "frmEMSS706.frx":1574
      End
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Left            =   7740
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   315
         Width           =   960
         _ExtentX        =   1693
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
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   3615
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin EMS.SmartTextBox txtReporterPosition 
         Height          =   315
         Left            =   1290
         TabIndex        =   5
         Top             =   5715
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.ComboSelect cboReporterName 
         Height          =   315
         Left            =   1290
         TabIndex        =   4
         Top             =   5370
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtAuditPosition 
         Height          =   315
         Left            =   4920
         TabIndex        =   7
         Top             =   5715
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.ComboSelect cboAuditName 
         Height          =   315
         Left            =   4920
         TabIndex        =   6
         Top             =   5370
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtHeadOffPosition 
         Height          =   315
         Left            =   8910
         TabIndex        =   9
         Top             =   5715
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.ComboSelect cboHeadOffName 
         Height          =   315
         Left            =   8910
         TabIndex        =   8
         Top             =   5370
         Width           =   2505
         _ExtentX        =   4419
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
      Begin VB.Label lblHeadOffPosition 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8190
         TabIndex        =   41
         Top             =   5715
         Width           =   600
      End
      Begin VB.Label lblHeadOff 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หัวหน้าหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7635
         TabIndex        =   40
         Top             =   5400
         Width           =   1185
      End
      Begin VB.Label lblAuditPosition 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4200
         TabIndex        =   39
         Top             =   5715
         Width           =   600
      End
      Begin VB.Label lblAudit 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หัวหน้าพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3990
         TabIndex        =   38
         Top             =   5430
         Width           =   810
      End
      Begin VB.Label lblReporterPosition 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   37
         Top             =   5715
         Width           =   600
      End
      Begin VB.Label lblReporter 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จนท. บัญชีพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   36
         Top             =   5430
         Width           =   1065
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6720
         TabIndex        =   27
         Top             =   315
         Width           =   975
      End
      Begin VB.Label lblPeriod 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประจำงวดที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   4560
         TabIndex        =   25
         Top             =   315
         Width           =   975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1755
         TabIndex        =   21
         Top             =   675
         Width           =   1260
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   2040
         TabIndex        =   20
         Top             =   315
         Width           =   975
      End
   End
   Begin EMS.SmartTextBox SmartTextBox3 
      Height          =   315
      Left            =   2580
      TabIndex        =   23
      Top             =   5220
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      InputStyle      =   1
      MaxValue        =   999999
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
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   16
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
Attribute VB_Name = "frmEMSS706"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mPassSearch As Boolean
Private mMode As Enum_ScrMode
Private mLock As clsLockUI
Private mAgrd As CGrdArray
Private mGrdEx As CGridEX

Private Const CH_PART_SUM_ID = 0
Private Const CH_ORG_ID = 1
Private Const CH_ORG_CODE = 2
Private Const CH_ORG_NAME = 3
Private Const CH_BUDGET_TYPE = 4
Private Const CH_BUDGET_YEAR = 5
Private Const CH_PAYMENT_PERIOD = 6
Private Const CH_CREATE_USER = 7
Private Const CH_CREATE_DATETIME = 8
Private Const CH_UPDATE_USER = 9
Private Const CH_UPDATE_DATETIME = 10
Private mData(CH_PART_SUM_ID To CH_UPDATE_DATETIME) As String

Private Const CS_PART_SUM_D_ID = 0
Private Const CS_PART_SUM_ID = 1
Private Const CS_PART_ID = 2
Private Const CS_PART_CODE = 3
Private Const CS_PART_NAME = 4
Private Const CS_MAKE_ID = 5
Private Const CS_MAKE_CODE = 6
Private Const CS_MAKE_NAME = 7
Private Const CS_UNIT_ID = 8
Private Const CS_UNIT_CODE = 9
Private Const CS_UNIT_SHORT_NAME = 10
Private Const CS_PART_TYPE_ID = 11
Private Const CS_PART_TYPE_CODE = 12
Private Const CS_PART_TYPE_NAME = 13
Private Const CS_PART_SIZE = 14
Private Const CS_BAL_FORWARD = 15
Private Const CS_IN_QTY = 16
Private Const CS_OUT_QTY = 17
Private Const CS_REMAIN_QTY = 18
Private Const CS_PRICE = 19
Private Const CS_TOTAL_PRICE = 20
Private Const CS_BAL_FORWARD_S = 21
Private Const CS_REC_QTY_S = 22
Private Const CS_PAY_QTY_S = 23
Private Const CS_REMAIN_QTY_S = 24
Private Const CS_INV_ID = 25

Private Const C_Column = 28
Private Const C_SEQ = 0
Private Const C_PART_TYPE_NAME = 1
Private Const C_MAKE_CODE = 2
Private Const C_PART_CODE = 3
Private Const C_PART_NAME = 4
Private Const C_BAL_FORWARD = 5
Private Const C_IN_QTY = 6
Private Const C_OUT_QTY = 7
Private Const C_REMAIN_QTY = 8
Private Const C_PRICE = 9
Private Const C_TOTAL_PRICE = 10
Private Const C_PART_SIZE = 11
Private Const C_UNIT_SHORT_NAME = 12
Private Const C_PART_SUM_D_ID = 13
Private Const C_PART_SUM_ID = 14
Private Const C_PART_ID = 15
Private Const C_MAKE_ID = 16
Private Const C_MAKE_NAME = 18
Private Const C_UNIT_ID = 19
Private Const C_UNIT_CODE = 20
Private Const C_PART_TYPE_ID = 21
Private Const C_PART_TYPE_CODE = 22
Private Const C_INV_ID = 23
Private Const C_BAL_FORWARD_S = 24
Private Const C_REC_QTY_S = 25
Private Const C_PAY_QTY_S = 26
Private Const C_REMAIN_QTY_S = 27

Private Const CP_INV_ID = 0
Private Const CP_PART_TYPE_ID = 1
Private Const CP_PART_TYPE_CODE = 2
Private Const CP_PART_TYPE_NAME = 3
Private Const CP_PART_ID = 4
Private Const CP_PART_CODE = 5
Private Const CP_PART_NAME = 6
Private Const CP_MAKE_ID = 7
Private Const CP_MAKE_CODE = 8
Private Const CP_MAKE_NAME = 9
Private Const CP_BAL_FORWARD = 10
Private Const CP_REC_QTY = 11
Private Const CP_PAY_QTY = 12
Private Const CP_REMAIN_QTY = 13
Private Const CP_PRICE = 14
Private Const CP_PART_SIZE = 15
Private Const CP_UNIT_ID = 16
Private Const CP_UNIT_CODE = 17
Private Const CP_UNIT_SHORT_NAME = 18
Private Const CP_BAL_FORWARD_S = 19
Private Const CP_REC_QTY_S = 20
Private Const CP_PAY_QTY_S = 21
Private Const CP_REMAIN_QTY_S = 22


Private Const MODULE_NAME = "frmEMSS706"
Private Const FORM_TITLE = "การสรุปวัสดุประจำงวด"
Private Const SCREEN_ID = "EMSS706"


Private Enum Enum_ScrMode
   Initial = 1
   accept = 2
   Except = 3
End Enum

Private Sub cboPeriod_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   
   If Trim$(txtBGYear.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBGYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtBGYear.Text)) < 4 Then
      cboPeriod.listindex = -1
      txtDate.Text = ""
      txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtOrgDesc.Text = gUser.Org_Name
      mAgrd.Clear
      mGrdEx.Rebind
      cboReporterName.Text = ""
      txtReporterPosition.Text = ""
      cboAuditName.Text = ""
      txtAuditPosition.Text = ""
      cboHeadOffName.Text = ""
      txtHeadOffPosition.Text = ""
      
      If cmdAccept.Enabled And cmdAccept.Visible Then
         cmdAccept.Visible = False
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
         
      mLock.UnlockUI
      txtBGYear.SetFocus
   Else
      cboReporterName.Text = ""
      txtReporterPosition.Text = ""
      cboAuditName.Text = ""
      txtAuditPosition.Text = ""
      cboHeadOffName.Text = ""
      txtHeadOffPosition.Text = ""
      Call E7_GetSummary(pErrCode)
   End If
   Call SetButton(Initial)
   If cmdAccept.Visible And cmdAccept.Enabled Then
      mLock.UnlockUI
      cmdAccept.SetFocus
   End If
   If cmdExcept.Visible And cmdExcept.Enabled Then
      mLock.UnlockUI
      cmdExcept.SetFocus
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPeriod_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccept_Click()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not CheckDisposal Then GoTo BEFORE_EXIT
   
   If Not E7_PartSummary(pErrCode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetButton(accept)
   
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

Private Sub cmdEditBalForward_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
    
   If mAgrd.ItemCount = 0 Then GoTo BEFORE_EXIT
    
   Dim frmEdit As frmEMSS754
   
   Set frmEdit = New frmEMSS754
   frmEdit.P_PART_SUM_D_ID = mAgrd(grdData.row, C_PART_SUM_D_ID)
   frmEdit.P_BAL_FORWARD = mAgrd(grdData.row, C_BAL_FORWARD)
   frmEdit.P_IN_QTY = mAgrd(grdData.row, C_IN_QTY)
   frmEdit.P_OUT_QTY = mAgrd(grdData.row, C_OUT_QTY)
   frmEdit.P_BAL_FORWARD_S = mAgrd(grdData.row, C_BAL_FORWARD_S)
   frmEdit.P_IN_QTY_S = mAgrd(grdData.row, C_REC_QTY_S)
   frmEdit.P_OUT_QTY_S = mAgrd(grdData.row, C_PAY_QTY_S)
   
   frmEdit.show vbModal
   
   If Not frmEdit.P_UPDATED Then
      GoTo BEFORE_EXIT
   End If
   
   mAgrd(grdData.row, C_BAL_FORWARD) = Format_Number(frmEdit.P_BAL_FORWARD, 0, True)
   mAgrd(grdData.row, C_REMAIN_QTY) = Format_Number(CLng(mAgrd(grdData.row, C_BAL_FORWARD)) + CLng(mAgrd(grdData.row, C_IN_QTY)) - CLng(mAgrd(grdData.row, C_OUT_QTY)), 0, True)
   mAgrd(grdData.row, C_BAL_FORWARD_S) = Format_Number(frmEdit.P_BAL_FORWARD_S, 0, True)
   mAgrd(grdData.row, C_REMAIN_QTY_S) = Format_Number(CLng(mAgrd(grdData.row, C_BAL_FORWARD_S)) + CLng(mAgrd(grdData.row, C_REC_QTY_S)) - CLng(mAgrd(grdData.row, C_PAY_QTY_S)), 0, True)
   mGrdEx.RefreshRowIndex (grdData.row)
   
BEFORE_EXIT:
   If Not frmEdit Is Nothing Then Unload frmEdit: Set frmEdit = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditBalForward_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExcept_Click()
On Error GoTo ErrHandle
Dim pErrCode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If MsgBox("ต้องการยกเลิกการสรุปวัสดุประจำงวด หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      txtBGYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not E7_DelSummary(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      
      cboPeriod.listindex = -1
      Call ClearField
      mAgrd.Clear
      mGrdEx.Rebind
      mPassSearch = False
      Call SetButton(Initial)
   End If
   'Call SetButton(Except)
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
    
   Login = True
   
End Function

Private Sub cmdPrint_Click()
 On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim mReport As clsRptEMSR706
   Set mReport = New clsRptEMSR706
   

   
'   mReport.C_FORM_NUMBER = "EMSS803"
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
'   Set mReport.SetCommitte = sDataCommitte
'   Set mReport.SetNoteHeader = sDataNoteHeader

   mReport.c_REPORT_ORG_ID = gUser.Org_ID
   mReport.C_BUDGET_YEAR = txtBGYear.Text
   mReport.C_PAYMENT_PERIOD = cboPeriod.ItemData(cboPeriod.listindex)
'   If m_strPartTypeID > 0 Then
'      mReport.C_PART_TYPE_ID = m_strPartTypeID
'   End If
   mReport.c_ORG_NAME = txtOrgDesc.Text
   
   If mAgrd.ItemCount = 0 Then
        mReport.C_COMM1_NAME = cboReporterName.Text
        mReport.C_COMM1_POS = txtReporterPosition.Text
        mReport.C_COMM2_NAME = cboAuditName.Text
        mReport.C_COMM2_POS = txtAuditPosition.Text
        mReport.C_COMM3_NAME = cboHeadOffName.Text
        mReport.C_COMM3_POS = txtHeadOffPosition.Text
   End If
   
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hWnd, True)
   End If
   Set mVSP = Nothing
   Set mReport = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintMin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call CallSearch
   If grdData.ItemCount > 0 Then
      cmdPrint.Enabled = True
   Else
      cmdPrint.Enabled = False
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

Private Sub CallSearch()
On Error GoTo ErrHandle
   Dim frm As Object
   Dim pErrCode As Long
   Set frm = New frmEMSS717
   Load frm
   If frm.LoadSuccess Then
      mLock.UnlockUI
      frm.show vbModal
      mLock.lockUI
      If frm.Selected Then
         txtBGYear.Text = frm.BUDGET_YEAR
         cboPeriod.listindex = val(Left$(frm.PAYMENT_PERIOD, 1)) - 1
         Call E7_GetSummary(pErrCode)
         Call SetButton(Initial)
      End If
   End If
   Unload frm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CallSearch")
   Err.Raise gErrhandler.LastErrNo, "CallSearch", gErrhandler.LastErrMsg
End Sub
Private Sub cmdView_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Select Case index
      Case 0
         Call CallSearch
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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

   If Not mLock.lockUI Then
      Exit Sub
   End If
         
   Set mAgrd = New CGrdArray
   Set mGrdEx = New CGridEX
   Call ClearField
   Call mAgrd.Init(C_Column)
   Call mGrdEx.InitObject(grdData, mAgrd, , False)
   mGrdEx.ColumnFormat(C_BAL_FORWARD + 1) = cfNumber
   mGrdEx.ColumnFormat(C_IN_QTY + 1) = cfNumber
   mGrdEx.ColumnFormat(C_OUT_QTY + 1) = cfNumber
   mGrdEx.ColumnFormat(C_PRICE + 1) = cfNumberFloat
   mGrdEx.ColumnFormat(C_REMAIN_QTY + 1) = cfNumber
   mGrdEx.ColumnFormat(C_TOTAL_PRICE + 1) = cfNumberFloat
   
   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdAccept.tag = "CONFIRM"
   cmdExcept.tag = "CANCEL"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdView(0).tag = "SEARCH"
   cmdEditBalForward.tag = "EDIT_BAL_FORWARD"
'   Call SetTagPermission(Me)
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetButton(Initial)
   mGrdEx.Prompt_Clear
   If gCurrBudgetEquipType = "F" Then
      Call cboPeriod.AddItem("12")
      cboPeriod.ItemData(cboPeriod.ListCount - 1) = 12
      Call cboPeriod.AddItem("24")
      cboPeriod.ItemData(cboPeriod.ListCount - 1) = 24
   ElseIf gCurrBudgetEquipType = "B" Then
      Call cboPeriod.AddItem("12")
      cboPeriod.ItemData(cboPeriod.ListCount - 1) = 12
      Call cboPeriod.AddItem("24")
      cboPeriod.ItemData(cboPeriod.ListCount - 1) = 24
   End If
   
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgDesc.Text = gUser.Org_Name
   
   cboReporterName.Clone = gCboOfficer
   cboReporterName.LockLevel = cbsOffice
   
   cboAuditName.Clone = gCboOfficer
   cboAuditName.LockLevel = cbsOffice
   
   cboHeadOffName.Clone = gCboOfficer
   cboHeadOffName.LockLevel = cbsOffice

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mGrdEx = New CGridEX
Set mAgrd = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 3, jgexAlignCenter) 'CONST_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 5, jgexAlignLeft) 'CONST_PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อพัสดุ", 5, jgexAlignCenter) 'CONST_PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 7, jgexAlignLeft) 'CONST_QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 5, jgexAlignLeft) 'CONST_UNIT_SHORT_NAME
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดยกมา", 6, jgexAlignRight) 'CONST_MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับมา", 6, jgexAlignRight) 'CONST_PART_TYPE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายไป", 6, jgexAlignRight) 'CONST_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 6, jgexAlignRight) 'CONST_PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 6, jgexAlignRight) 'CONST_MAKE_ID
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 6, jgexAlignRight) 'CONST_MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาด", 6, jgexAlignLeft) 'CONST_UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 6, jgexAlignLeft) 'CONST_UNIT_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'CONST_PART_TYPE_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'CONST_PART_TYPE_NAME

   m_TotalWidth = 73

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mAgrd.Init(C_Column)
   Call mGrdEx.InitObject(grdData, mAgrd, , False)
   Call mGrdEx.Rebind

   mGrdEx.AutoSortColumn = True
   mGrdEx.NotColumnResize = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
   If mMode = accept Then
      Call ClearField
      mAgrd.Clear
      mGrdEx.Rebind
      mPassSearch = False
   Else
      mPassSearch = True
      mGrdEx.Rebind
   End If
   Call SetButton(Initial)
End Sub

Private Sub cmdEdit_Click()
   
   Call SetButton(Edit)

End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   ValidateData = False
   
   If Trim$(txtBGYear.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBGYear.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Len(Trim$(txtBGYear.Text)) < 4 Then
      'Call MsgBox(GetMsg(Missing_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBGYear.SetFocus
      GoTo BEFORE_EXIT
   ElseIf cboPeriod.listindex < 0 Then
      Call MsgBox(GetMsg(Missing_Data, lblPeriod.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboPeriod.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(cboReporterName.Text) > 0 Or GetLenght(txtReporterPosition.Text) > 0 Then
      If GetLenght(cboReporterName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อ " & lblReporter.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboReporterName.Enabled Then
            cboReporterName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtReporterPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่ง " & lblReporter.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtReporterPosition.Enabled Then
            txtReporterPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If GetLenght(cboAuditName.Text) > 0 Or GetLenght(txtAuditPosition.Text) > 0 Then
      If GetLenght(cboAuditName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อ" & lblAudit.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboAuditName.Enabled Then
            cboAuditName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtAuditPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblAudit.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtAuditPosition.Enabled Then
            txtAuditPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If GetLenght(cboHeadOffName.Text) > 0 Or GetLenght(txtHeadOffPosition.Text) > 0 Then
      If GetLenght(cboHeadOffName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อ" & lblHeadOff.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If cboHeadOffName.Enabled Then
            cboHeadOffName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtHeadOffPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblHeadOff.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtHeadOffPosition.Enabled Then
            txtHeadOffPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboReporterName)
   Call cls.AddCombo(cboAuditName)
   Call cls.AddCombo(cboHeadOffName)
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim Response As Variant
Dim pErrCode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT

   'Response = MsgBox("โปรดตรวจสอบรายการในงวดให้ครบถ้วน ก่อนทำการสรุปข้อมูล", vbQuestion + vbYesNo, "การสรุปวัสดุประจำงวด")
   If mMode = accept Then
      If Not E7_InsSummary(pErrCode) Then
         GoTo BEFORE_EXIT
      Else
         Call E7_GetSummary(pErrCode)
         Call SetButton(Initial)
      End If
'      If Not E7_GetSummary(pErrCode) Then
'         GoTo BEFORE_EXIT
'      End If
   ElseIf mMode = Except Then
      If Not E7_DelSummary(pErrCode) Then
         GoTo BEFORE_EXIT
      Else
         Call E7_GetSummary(pErrCode)
         Call SetButton(Initial)
      End If
      Call ClearField
      mAgrd.Clear
      mGrdEx.Rebind
      mPassSearch = False
   End If
   Call SetButton(Initial)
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


Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim obj As control
   mMode = p_iActMode
   
   cmdEditBalForward.Visible = False
   
   Select Case p_iActMode
        Case Initial
            txtBGYear.Enabled = True And EnableByPerm(cmdSearch)
            cboPeriod.Enabled = True And EnableByPerm(cmdSearch)
            cmdAccept.Enabled = True And EnableByPerm(cmdAccept)
            cmdExcept.Enabled = True And EnableByPerm(cmdExcept)
            cmdSearch.Enabled = True And EnableByPerm(cmdSearch)
            cmdView(0).Enabled = True And EnableByPerm(cmdView(0))
            cmdPrint.Enabled = True And EnableByPerm(cmdPrint)
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            'cmdEditBalForward.Enabled = True And EnableByPerm(cmdEditBalForward)
            If mPassSearch Then
               If val(mData(CH_PART_SUM_ID)) > 0 Then
                  cmdAccept.Visible = False
                  cmdExcept.Visible = True
                  cmdPrint.Visible = True
               Else
                  cmdAccept.Visible = True
                  cmdExcept.Visible = False
                  cmdPrint.Visible = False
               End If
               
               'cmdEditBalForward.Visible = True And EnableByPerm(cmdEditBalForward) And Not Len(mData(CH_PART_SUM_ID)) = 0
            Else
               cmdAccept.Visible = False
               cmdExcept.Visible = False
               cmdPrint.Visible = False
               'cmdEditBalForward.Visible = False
            End If
            cmdSearch.Visible = True
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdExit.Visible = True
            If txtBGYear.Visible And txtBGYear.Enabled Then
               mLock.UnlockUI
               txtBGYear.SetFocus
            End If
            
            cboReporterName.Enabled = False
            txtReporterPosition.Enabled = False
            cboAuditName.Enabled = False
            txtAuditPosition.Enabled = False
            cboHeadOffName.Enabled = False
            txtHeadOffPosition.Enabled = False
                       
        Case accept
            txtBGYear.Enabled = False
            cmdView(0).Enabled = False
            cboPeriod.Enabled = False
            
            cmdAccept.Enabled = False
            cmdExcept.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAccept.Visible = True
            cmdExcept.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            'cmdEditBalForward.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            
            cboReporterName.Enabled = True
            txtReporterPosition.Enabled = True
            cboAuditName.Enabled = True
            txtAuditPosition.Enabled = True
            cboHeadOffName.Enabled = True
            txtHeadOffPosition.Enabled = True
            
        Case Except
            txtBGYear.Enabled = False
            cboPeriod.Enabled = False
            
            cmdAccept.Enabled = False
            cmdExcept.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAccept.Visible = False
            cmdExcept.Visible = True
            cmdSearch.Visible = False
            'cmdEditBalForward.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            
            cboReporterName.Enabled = False
            txtReporterPosition.Enabled = False
            cboAuditName.Enabled = False
            txtAuditPosition.Enabled = False
            cboHeadOffName.Enabled = False
            txtHeadOffPosition.Enabled = False
        
        Case Else
            MsgBox "NO CASE"
   
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgDesc.Text = gUser.Org_Name

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function E7_GetSummary(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(0 To C_Column - 1) As String
Dim pData2() As String
Dim i As Long
Dim blnCondition As Boolean
Dim lngRowCount As Long, lngColCount As Long
Dim pServiceName As String
Dim pCode As String
Dim pMsgDetail As String
E7_GetSummary = False
blnCondition = False
pSASD = gSASc.SASDAlloc
mAgrd.Clear
mGrdEx.Rebind
For i = LBound(mData()) To UBound(mData())
   mData(i) = ""
Next i

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", cboPeriod.ItemData(cboPeriod.listindex)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
pServiceName = "E7_GetSummary"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
If Not CallService(gSASc, "E7_GetSummary", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

mPassSearch = True

'Check data
'12/11/2004 Suebsak
   pCode = SASDGetValue(gSASc, rcode, "RET_CODE")
   If pCode = RET_DATA_NOT_FOUND Then
      pMsgDetail = lblBudgetYear.Caption & " " & txtBGYear.Text & " " & lblPeriod.Caption & " " & cboPeriod.List(cboPeriod.listindex) & _
                   vbNewLine & vbNewLine & "กรุณาจัดทำการสรุปวัสดุประจำงวดก่อน หรือ เปลี่ยนปีงบประมาณ หรือ ประจำงวดที่ ของการสรุปวัสดุประจำงวด"
   Else
      pMsgDetail = ""
   End If
   
   If Not SASDShow_Return_Get(gSASc, rcode, Errcode, , , pMsgDetail) Then GoTo BEFORE_EXIT
   
   

'Output Data
mData(CH_PART_SUM_ID) = SASDGetValue(gSASc, rcode, "PART_SUM_ID")
mData(CH_ORG_ID) = SASDGetValue(gSASc, rcode, "ORG_ID")
mData(CH_ORG_CODE) = SASDGetValue(gSASc, rcode, "ORG_CODE")
mData(CH_ORG_NAME) = SASDGetValue(gSASc, rcode, "ORG_NAME")
mData(CH_BUDGET_TYPE) = SASDGetValue(gSASc, rcode, "BUDGET_TYPE")
mData(CH_BUDGET_YEAR) = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
mData(CH_PAYMENT_PERIOD) = SASDGetValue(gSASc, rcode, "PAYMENT_PERIOD")
mData(CH_CREATE_USER) = SASDGetValue(gSASc, rcode, "CREATE_USER")
mData(CH_CREATE_DATETIME) = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
mData(CH_UPDATE_USER) = SASDGetValue(gSASc, rcode, "UPDATE_USER")
mData(CH_UPDATE_DATETIME) = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")

cboReporterName.Text = SASDGetValue(gSASc, rcode, "REPORTER_NAME")
txtReporterPosition.Text = SASDGetValue(gSASc, rcode, "REPORTER_POS")

cboAuditName.Text = SASDGetValue(gSASc, rcode, "AUDITOR_NAME")
txtAuditPosition.Text = SASDGetValue(gSASc, rcode, "AUDITOR_POS")

cboHeadOffName.Text = SASDGetValue(gSASc, rcode, "HEAD_OFF_NAME")
txtHeadOffPosition.Text = SASDGetValue(gSASc, rcode, "HEAD_OFF_POS")

lngRowCount = SASDGetValue(gSASc, rcode, row_count)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)


For i = 0 To lngRowCount - 1
   pData2 = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
   pData(C_SEQ) = i + 1
   pData(C_PART_SUM_D_ID) = pData2(CS_PART_SUM_D_ID)
   pData(C_PART_SUM_ID) = pData2(CS_PART_SUM_ID)
   pData(C_PART_ID) = pData2(CS_PART_ID)
   pData(C_PART_CODE) = pData2(CS_PART_CODE)
   pData(C_PART_NAME) = pData2(CS_PART_NAME)
   pData(C_MAKE_ID) = pData2(CS_MAKE_ID)
   pData(C_MAKE_CODE) = pData2(CS_MAKE_CODE)
   pData(C_MAKE_NAME) = pData2(CS_MAKE_NAME)
   pData(C_UNIT_ID) = pData2(CS_UNIT_ID)
   pData(C_UNIT_CODE) = pData2(CS_UNIT_CODE)
   pData(C_UNIT_SHORT_NAME) = pData2(CS_UNIT_SHORT_NAME)
   pData(C_PART_TYPE_ID) = pData2(CS_PART_TYPE_ID)
   pData(C_PART_TYPE_CODE) = pData2(CS_PART_TYPE_CODE)
   pData(C_PART_TYPE_NAME) = pData2(CS_PART_TYPE_NAME)
   pData(C_PART_SIZE) = pData2(CS_PART_SIZE)
   
   pData(C_BAL_FORWARD) = Format_Number(pData2(CS_BAL_FORWARD), 0, True)
   pData(C_IN_QTY) = Format_Number(pData2(CS_IN_QTY), 0, True)
   pData(C_OUT_QTY) = Format_Number(pData2(CS_OUT_QTY), 0, True)
   pData(C_REMAIN_QTY) = Format_Number(pData2(CS_REMAIN_QTY), 0, True)
   pData(C_PRICE) = Format_Number(pData2(CS_PRICE), 2, True)
   pData(C_TOTAL_PRICE) = Format_Number(pData2(CS_TOTAL_PRICE), 2, True)
   pData(C_BAL_FORWARD_S) = Format_Number(pData2(CS_BAL_FORWARD_S), 0, True)
   pData(C_REC_QTY_S) = Format_Number(pData2(CS_REC_QTY_S), 0, True)
   pData(C_PAY_QTY_S) = Format_Number(pData2(CS_PAY_QTY_S), 0, True)
   pData(C_REMAIN_QTY_S) = Format_Number(pData2(CS_REMAIN_QTY_S), 0, True)
   
   mAgrd.Add pData
Next i
cboPeriod.listindex = val(Left$(mData(CH_PAYMENT_PERIOD), 1)) - 1
txtDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
txtOrgCode.Text = mData(CH_ORG_CODE) & "-" & "00"
txtOrgDesc.Text = mData(CH_ORG_NAME)
txtCreateDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), False))
txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), False))
txtCreateUser.Text = mData(CH_CREATE_USER)
txtUpdateUser.Text = mData(CH_UPDATE_USER)
mGrdEx.Rebind
E7_GetSummary = True
Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_GetSummary")
   Err.Raise gErrhandler.LastErrNo, "E7_GetSummary", gErrhandler.LastErrMsg
End Function

Private Function CheckDisposal() As Boolean
   On Error GoTo ErrHandle
   Dim ListMsg As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim Rowcount As Long
   Dim out_DOC_NO As String
   Dim tmp_DOC_NO As String
   Dim lng_DOC_NO As Long
   Dim blnEOF As Boolean
   
   CheckDisposal = False


      pSASD = gSASc.SASDAlloc
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", cboPeriod.ItemData(cboPeriod.listindex)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
           
      If Not modUtil.CallService(gSASc, "E7_CheckTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      out_DOC_NO = SASDGetValue(gSASc, rcode, "DOC_NO")
      Rowcount = val(SASDGetValue(gSASc, rcode, row_count))
      lng_DOC_NO = 1
      ListMsg = ""
      
      If Rowcount > 0 Then
         ListMsg = "มีการจำหน่ายพัสดุชำรุดและชำระเงินครบแล้ว แต่ยังไม่มีการบันทึกการจำหน่ายอะไหล่ จำนวน " & Rowcount & " รายการ พ.1-26 เลขที่ "
      End If
      
      For i = 1 To Rowcount
         tmp_DOC_NO = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
         If tmp_DOC_NO <> "" Then
            If i = 1 Then
               ListMsg = ListMsg & vbCrLf & tmp_DOC_NO
            Else
                ListMsg = ListMsg & ", " & tmp_DOC_NO
            End If
         End If
      Next i
                
      If ListMsg <> "" Then
'         If MsgBox(ListMsg, vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
         Call MsgBox(ListMsg, vbOKOnly + vbExclamation, "ข้อผิดพลาด")
         GoTo BEFORE_EXIT
      End If
      
      CheckDisposal = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDisposal")
   Err.Raise gErrhandler.LastErrNo, "CheckDisposal", gErrhandler.LastErrMsg
End Function

Private Function E7_PartSummary(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim pData(0 To C_Column - 1) As String
Dim pData2() As String
Dim blnCondition As Boolean
Dim lngRowCount As Long
Dim lngColCount As Long
Dim iServiceOption As Long
Dim pServiceName As String
Dim lngRetCode As Long
Dim strRetMsg As String

Dim s As String
Dim i As Long
   E7_PartSummary = False
   
   blnCondition = False
   pSASD = gSASc.SASDAlloc
   mAgrd.Clear
   For i = LBound(mData()) To UBound(mData())
      mData(i) = ""
   Next i

   For iServiceOption = 1 To 2
      If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CStr(iServiceOption)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", cboPeriod.ItemData(cboPeriod.listindex)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
      pServiceName = "E7_PartSummary"
      
      If Not CallService(gSASc, "E7_PartSummary", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      
      If iServiceOption = 1 Then
         s = gSASc.SASDGetValue(rcode, "SHOW_CONFIRM_DIALOG")
         If s = "Y" Then
            s = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
            If MsgBox(s, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
               GoTo BEFORE_EXIT
            End If
            GoTo END_LOOP
         End If
      End If
      
      Call SASDShow_Return_Get(gSASc, rcode, lngRetCode, strRetMsg, False)
      
      Exit For
END_LOOP:
   Next
   
   If lngRetCode <> RET_OK And lngRetCode <> RET_DATA_NOT_FOUND Then
      GoTo BEFORE_EXIT
   End If
   
   mPassSearch = True

   'Output Data
   lngRowCount = val(SASDGetValue(gSASc, rcode, row_count))
   lngColCount = val(SASDGetValue(gSASc, rcode, COL_COUNT))

   For i = 0 To lngRowCount - 1
      pData2 = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      pData(C_SEQ) = i + 1
      pData(C_INV_ID) = pData2(CP_INV_ID)
      pData(C_PART_TYPE_ID) = pData2(CP_PART_TYPE_ID)
      pData(C_PART_TYPE_CODE) = pData2(CP_PART_TYPE_CODE)
      pData(C_PART_TYPE_NAME) = pData2(CP_PART_TYPE_NAME)
      pData(C_MAKE_ID) = pData2(CP_MAKE_ID)
      pData(C_MAKE_CODE) = pData2(CP_MAKE_CODE)
      pData(C_MAKE_NAME) = pData2(CP_MAKE_NAME)
      
      pData(C_BAL_FORWARD) = Format_Number(pData2(CP_BAL_FORWARD), 0, True)
      pData(C_IN_QTY) = Format_Number(pData2(CP_REC_QTY), 0, True)
      pData(C_OUT_QTY) = Format_Number(pData2(CP_PAY_QTY), 0, True)
      pData(C_REMAIN_QTY) = Format_Number(pData2(CP_REMAIN_QTY), 0, True)
      pData(C_PRICE) = Format_Number(pData2(CP_PRICE), 2, True)
      
      pData(C_PART_SIZE) = pData2(CP_PART_SIZE)
      pData(C_UNIT_ID) = pData2(CP_UNIT_ID)
      pData(C_UNIT_CODE) = pData2(CP_UNIT_CODE)
      pData(C_UNIT_SHORT_NAME) = pData2(CP_UNIT_SHORT_NAME)
      pData(C_PART_SUM_ID) = ""
      pData(C_PART_ID) = pData2(CP_PART_ID)
      pData(C_PART_CODE) = pData2(CP_PART_CODE)
      pData(C_PART_NAME) = pData2(CP_PART_NAME)
      pData(C_PART_TYPE_ID) = ""
      
      pData(C_TOTAL_PRICE) = Format_Number(val(pData2(CP_REMAIN_QTY)) * val(pData2(CP_PRICE)), 2, True)
      
      pData(C_BAL_FORWARD_S) = Format_Number(pData2(CP_BAL_FORWARD_S), 0, True)
      pData(C_REC_QTY_S) = Format_Number(pData2(CP_REC_QTY_S), 0, True)
      pData(C_PAY_QTY_S) = Format_Number(pData2(CP_PAY_QTY_S), 0, True)
      pData(C_REMAIN_QTY_S) = Format_Number(pData2(CP_REMAIN_QTY_S), 0, True)
      
      mAgrd.Add pData
   Next i

   txtDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
   If mData(CH_ORG_CODE) <> "" Then
      txtOrgCode.Text = mData(CH_ORG_CODE) & "-" & "00"
   End If
   If mData(CH_ORG_NAME) <> "" Then
      txtOrgDesc.Text = mData(CH_ORG_NAME)
   End If
   txtCreateDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), True))
   txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
   txtCreateUser.Text = mData(CH_CREATE_USER)
   txtUpdateUser.Text = mData(CH_UPDATE_USER)
   mGrdEx.Rebind

E7_PartSummary = True
BEFORE_EXIT:
   Call gSASc.SASDFree(pSASD)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_PartSummary")
   Err.Raise gErrhandler.LastErrNo, "E7_PartSummary", gErrhandler.LastErrMsg
End Function

Private Function E7_InsSummary(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(0 To C_Column - 1) As String
   Dim pData2() As String
   Dim blnCondition As Boolean
   Dim lngRowCount As Long, lngColCount As Long
   Dim iServiceOption As Long
   Dim pServiceName As String
   Dim s As String
   Dim i As Long
   Dim strRetMsg As String
   Dim lngRetCode As Long

   E7_InsSummary = False
   
   blnCondition = False
   pSASD = gSASc.SASDAlloc
   mAgrd.Clear
   For i = LBound(mData()) To UBound(mData())
      mData(i) = ""
   Next i

   For iServiceOption = 1 To 2
      If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CStr(iServiceOption)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", cboPeriod.ItemData(cboPeriod.listindex)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSASc, pSASD, "REPORTER_NAME", Trim$(cboReporterName.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "REPORTER_POS", Trim$(txtReporterPosition.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "AUDITOR_NAME", Trim$(cboAuditName.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "AUDITOR_POS", Trim$(txtAuditPosition.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then GoTo BEFORE_EXIT
      
      pServiceName = "E7_InsSummary"
   
      If Not CallService(gSASc, "E7_InsSummary", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      
      If iServiceOption = 1 Then
         s = gSASc.SASDGetValue(rcode, "SHOW_CONFIRM_DIALOG")
         If s = "Y" Then
            s = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
            If MsgBox(s, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
               GoTo BEFORE_EXIT
            End If
            GoTo END_LOOP
         End If
      End If
      
      Call SASDShow_Return_Insert(gSASc, rcode, lngRetCode, strRetMsg, False)
      If lngRetCode <> RET_OK And lngRetCode <> RET_DATA_NOT_FOUND Then
         GoTo BEFORE_EXIT
      End If
      
      Exit For
END_LOOP:
   Next iServiceOption

   mData(CH_PART_SUM_ID) = SASDGetValue(gSASc, rcode, "PART_SUM_ID")
   mData(CH_ORG_ID) = SASDGetValue(gSASc, rcode, "ORG_ID")
   mData(CH_ORG_CODE) = SASDGetValue(gSASc, rcode, "ORG_CODE")
   mData(CH_ORG_NAME) = SASDGetValue(gSASc, rcode, "ORG_NAME")
   mData(CH_BUDGET_TYPE) = SASDGetValue(gSASc, rcode, "BUDGET_TYPE")
   mData(CH_BUDGET_YEAR) = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
   mData(CH_PAYMENT_PERIOD) = SASDGetValue(gSASc, rcode, "PAYMENT_PERIOD")
   mData(CH_CREATE_USER) = SASDGetValue(gSASc, rcode, "CREATE_USER")
   mData(CH_CREATE_DATETIME) = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
   mData(CH_UPDATE_USER) = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   mData(CH_UPDATE_DATETIME) = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")

   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = CLng(SASDGetValue(gSASc, rcode, COL_COUNT))


   For i = 0 To lngRowCount - 1
      pData2 = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      pData(C_SEQ) = i + 1
      pData(C_PART_SUM_ID) = pData2(CS_PART_SUM_ID)
      pData(C_PART_ID) = pData2(CS_PART_ID)
      pData(C_PART_CODE) = pData2(CS_PART_CODE)
      pData(C_PART_NAME) = pData2(CS_PART_NAME)
      pData(C_MAKE_ID) = pData2(CS_MAKE_ID)
      pData(C_MAKE_CODE) = pData2(CS_MAKE_CODE)
      pData(C_MAKE_NAME) = pData2(CS_MAKE_NAME)
      pData(C_UNIT_ID) = pData2(CS_UNIT_ID)
      pData(C_UNIT_CODE) = pData2(CS_UNIT_CODE)
      pData(C_UNIT_SHORT_NAME) = pData2(CS_UNIT_SHORT_NAME)
      pData(C_PART_TYPE_ID) = pData2(CS_PART_TYPE_ID)
      pData(C_PART_TYPE_CODE) = pData2(CS_PART_TYPE_CODE)
      pData(C_PART_TYPE_NAME) = pData2(CS_PART_TYPE_NAME)
      pData(C_PART_SIZE) = pData2(CS_PART_SIZE)
      
      pData(C_BAL_FORWARD) = Format_Number(pData2(CS_BAL_FORWARD), 0, True)
      pData(C_IN_QTY) = Format_Number(pData2(CS_IN_QTY), 0, True)
      pData(C_OUT_QTY) = Format_Number(pData2(CS_OUT_QTY), 0, True)
      pData(C_REMAIN_QTY) = Format_Number(pData2(CS_REMAIN_QTY), 0, True)
      pData(C_PRICE) = Format_Number(pData2(CS_PRICE), 2, True)
      pData(C_TOTAL_PRICE) = Format_Number(pData2(CS_TOTAL_PRICE), 2, True)
      pData(C_BAL_FORWARD_S) = Format_Number(pData2(CS_BAL_FORWARD_S), 0, True)
      pData(C_REC_QTY_S) = Format_Number(pData2(CS_REC_QTY_S), 0, True)
      pData(C_PAY_QTY_S) = Format_Number(pData2(CS_PAY_QTY_S), 0, True)
      pData(C_REMAIN_QTY_S) = Format_Number(pData2(CS_REMAIN_QTY_S), 0, True)
     
      mAgrd.Add pData
   Next i
   cboPeriod.listindex = val(Left$(mData(CH_PAYMENT_PERIOD), 1)) - 1
   txtDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
   If mData(CH_ORG_CODE) <> "" Then
      txtOrgCode.Text = mData(CH_ORG_CODE) & "-" & "00"
   End If
   If mData(CH_ORG_NAME) <> "" Then
      txtOrgDesc.Text = mData(CH_ORG_NAME)
   End If
   txtCreateDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), False))
   txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), False))
   txtCreateUser.Text = mData(CH_CREATE_USER)
   txtUpdateUser.Text = mData(CH_UPDATE_USER)
   mGrdEx.Rebind

   E7_InsSummary = True
BEFORE_EXIT:
   Call gSASc.SASDFree(pSASD)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_InsSummary")
   Err.Raise gErrhandler.LastErrNo, "E7_InsSummary", gErrhandler.LastErrMsg
End Function

Private Function E7_DelSummary(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pServiceName As String
E7_DelSummary = False

pSASD = gSASc.SASDAlloc

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtBGYear.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PART_SUM_ID", mData(CH_PART_SUM_ID)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", cboPeriod.ItemData(cboPeriod.listindex)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
pServiceName = "E7_DelSummary"

'rcode = gSASc.CallService(pServiceName, pSASD, 60)
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_DELETE_FAIL, , pServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

If Not CallService(gSASc, "E7_DelSummary", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

E7_DelSummary = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_DelSummary")
   Err.Raise gErrhandler.LastErrNo, "E7_DelSummary", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdEx = Nothing
   Set frmEMSS706 = Nothing
   frmMainMenu.show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBGYear_Change()
On Error GoTo ErrHandle

   'cboPeriod.ListIndex = -1
   txtDate.Text = ""
   txtOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgDesc.Text = gUser.Org_Name
   cboReporterName.Text = ""
   txtReporterPosition.Text = ""
   cboAuditName.Text = ""
   txtAuditPosition.Text = ""
   cboHeadOffName.Text = ""
   txtHeadOffPosition.Text = ""
   
'   If cmdAccept.Enabled And cmdAccept.Visible Then
'      cmdAccept.Visible = False
'   End If
   
   mPassSearch = False
   Call SetButton(Initial)
   
   mAgrd.Clear
   mGrdEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBGYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBGYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim pErrCode As Long
   If KeyAscii = vbKeyReturn Then
      
      If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
      
'      If Trim$(txtBGYear.Text) = "" Then
'         Call MsgBox(GetMsg(Missing_Data, lblBudgetYear.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtBGYear.SetFocus
'         GoTo BEFORE_EXIT
'      ElseIf Len(Trim$(txtBGYear.Text)) < 4 Then
'         'Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         If cmdAccept.Enabled And cmdAccept.Visible Then
'            cmdAccept.Visible = False
'         Else
'            If cboPeriod.listindex = -1 Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            End If
'         End If
'         mLock.UnlockUI
'         txtBGYear.SetFocus
'         GoTo BEFORE_EXIT
'      End If
      If Not EmsValidate_BudgetYear(txtBGYear.Text, , True) Then
         mLock.UnlockUI
         Call CtrlSetFocus(txtBGYear)
         GoTo BEFORE_EXIT
      End If
         
      If cboPeriod.listindex < 0 Then
         Call MsgBox(GetMsg(Missing_Data, lblPeriod.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         cboPeriod.SetFocus
         GoTo BEFORE_EXIT
      End If
      Call E7_GetSummary(pErrCode)
      Call SetButton(Initial)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBGYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReporterName_Click()
   txtReporterPosition.Text = cboReporterName.Text2
End Sub

Private Sub cboReporterName_Change()
   txtReporterPosition.Text = cboReporterName.Text2
End Sub

Private Sub cboAuditName_Click()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboAuditName_Change()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboHeadOffName_Click()
   txtHeadOffPosition.Text = cboHeadOffName.Text2
End Sub

Private Sub cboHeadOffName_Change()
   txtHeadOffPosition.Text = cboHeadOffName.Text2
End Sub

