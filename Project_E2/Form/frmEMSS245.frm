VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS245 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7230
   ClientLeft      =   -30
   ClientTop       =   765
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin GridEX20.GridEX GridEX1 
      Height          =   3510
      Left            =   120
      TabIndex        =   49
      Top             =   2940
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   6191
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS245.frx":0000
      FormatStyle(2)  =   "frmEMSS245.frx":015C
      FormatStyle(3)  =   "frmEMSS245.frx":020C
      FormatStyle(4)  =   "frmEMSS245.frx":02C0
      FormatStyle(5)  =   "frmEMSS245.frx":0398
      FormatStyle(6)  =   "frmEMSS245.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS245.frx":0530
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   34
      Top             =   6480
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   26
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   27
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Left            =   10260
      TabIndex        =   29
      Top             =   6570
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2895
      Left            =   120
      TabIndex        =   30
      Top             =   0
      Width           =   11475
      Begin EMS.SmartTextBox txtMfgYear 
         Height          =   315
         Left            =   7680
         TabIndex        =   20
         Top             =   2040
         Width           =   975
         _ExtentX        =   1720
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
      Begin EMS.SmartTextBox txtToRentGroupCode 
         Height          =   315
         Left            =   6060
         TabIndex        =   16
         Top             =   1650
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtToEqTypeCode 
         Height          =   315
         Left            =   6060
         TabIndex        =   12
         Top             =   1275
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtFromRentGroupCode 
         Height          =   315
         Left            =   1920
         TabIndex        =   14
         Top             =   1650
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtFromEqTypeCode 
         Height          =   315
         Left            =   1920
         TabIndex        =   10
         Top             =   1275
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   735
         Left            =   2760
         TabIndex        =   47
         Top             =   135
         Width           =   7065
         Begin VB.CheckBox chkRateTypeK 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตามกลุ่มเครื่องจักรกลและยี่ห้อเครื่องจักรกล"
            Height          =   285
            Left            =   3600
            TabIndex        =   2
            Top             =   130
            Width           =   3330
         End
         Begin VB.CheckBox chkRateTypeG 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตามกลุ่มเครื่องจักรกล"
            Height          =   285
            Left            =   135
            TabIndex        =   1
            Top             =   130
            Width           =   2175
         End
         Begin VB.CheckBox chkRateTypeD 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตามหมายเลขเครื่องจักรกล"
            Height          =   285
            Left            =   3600
            TabIndex        =   4
            Top             =   405
            Width           =   2940
         End
         Begin VB.CheckBox chkRateTypeM 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตามกลุ่มเครื่องจักรกล ยี่ห้อ รุ่น ปีที่ผลิต"
            Height          =   285
            Left            =   120
            TabIndex        =   3
            Top             =   405
            Width           =   3360
         End
      End
      Begin VB.CheckBox chkRateTypeA 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทั้งหมด"
         Height          =   285
         Left            =   1920
         TabIndex        =   0
         Top             =   270
         Width           =   855
      End
      Begin VB.ComboBox cboRentType 
         Height          =   315
         Left            =   4560
         TabIndex        =   19
         Top             =   2040
         Width           =   1680
      End
      Begin VB.ComboBox cboRateDoh 
         Height          =   315
         ItemData        =   "frmEMSS245.frx":0708
         Left            =   1920
         List            =   "frmEMSS245.frx":070A
         TabIndex        =   18
         Top             =   2040
         Width           =   1200
      End
      Begin VB.CommandButton cmdFromEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2600
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1280
         Width           =   315
      End
      Begin VB.CommandButton cmdToEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6720
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1280
         Width           =   315
      End
      Begin VB.CommandButton cmdFromRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2600
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1650
         Width           =   315
      End
      Begin VB.CommandButton cmdToRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6720
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1650
         Width           =   315
      End
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3225
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   2400
         Width           =   360
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   9000
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   915
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5880
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   915
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9975
         TabIndex        =   23
         Top             =   315
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9975
         TabIndex        =   24
         Top             =   675
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4560
         TabIndex        =   6
         Top             =   915
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   7680
         TabIndex        =   8
         Top             =   915
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1920
         TabIndex        =   5
         Top             =   900
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin MSMask.MaskEdBox mskDohNo 
         Height          =   300
         Left            =   1920
         TabIndex        =   21
         Top             =   2400
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtToRentGroupName 
         Height          =   315
         Left            =   7080
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   1650
         Width           =   2670
         _ExtentX        =   4710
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
      Begin EMS.SmartTextBox txtFromRentGroupName 
         Height          =   315
         Left            =   2970
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   1650
         Width           =   2640
         _ExtentX        =   4657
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
      Begin EMS.SmartTextBox txtToEqTypeName 
         Height          =   315
         Left            =   7080
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   1275
         Width           =   2670
         _ExtentX        =   4710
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
      Begin EMS.SmartTextBox txtFromEqTypeName 
         Height          =   315
         Left            =   2970
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   1275
         Width           =   2640
         _ExtentX        =   4657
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
      Begin VB.Label lblMfgYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ. ที่ผลิต"
         Height          =   255
         Left            =   6720
         TabIndex        =   48
         Top             =   2085
         Width           =   975
      End
      Begin VB.Label lblRateType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "บัญชัอัตราค่าเช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   46
         Top             =   300
         Width           =   1140
      End
      Begin VB.Label lblRentType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทค่าเช่า"
         Height          =   195
         Left            =   3480
         TabIndex        =   45
         Top             =   2085
         Width           =   990
      End
      Begin VB.Label lblRateDoh 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อัตราค่าเช่า"
         Height          =   195
         Left            =   880
         TabIndex        =   44
         Top             =   2080
         Width           =   795
      End
      Begin VB.Label lblEqTypeTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   43
         Top             =   1320
         Width           =   180
      End
      Begin VB.Label lblFrRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   340
         TabIndex        =   40
         Top             =   1680
         Width           =   1365
      End
      Begin VB.Label lblToRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5760
         TabIndex        =   39
         Top             =   1680
         Width           =   180
      End
      Begin VB.Label lblDohNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   140
         TabIndex        =   36
         Top             =   2440
         Width           =   1560
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   820
         TabIndex        =   35
         Top             =   900
         Width           =   915
      End
      Begin VB.Label lblEffDateTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7440
         TabIndex        =   33
         Top             =   960
         Width           =   180
      End
      Begin VB.Label lblEffDateFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เริ่มใช้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3720
         TabIndex        =   32
         Top             =   960
         Width           =   780
      End
      Begin VB.Label lblEqTypeFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   500
         TabIndex        =   31
         Top             =   1320
         Width           =   1200
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลง File"
      Height          =   375
      Left            =   120
      TabIndex        =   25
      Top             =   6570
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7590
      Top             =   6570
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS245"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS245"
Private Const SCREEN_ID = "EMSS245"
Private Const TITLE_NAME = "สืบค้นข้อมูลหลักบัญชีอัตราค่าเช่าเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private mRant_Type() As String
Private mRant_Job() As String

Private mClsReport As clsReport
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private mRateTypeA As String
Private mRateTypeG As String
Private mRateTypeK As String
Private mRateTypeM As String
Private mRateTypeD As String
Private mRentType() As String
Private mRentTypeCode As String
Private mRateDoh As String
Private mDohNo As String
Private mFormatMachine As String

Private Const CONST_RATE_DOH_I = "I" ' ในกรม
Private Const CONST_RATE_DOH_O = "O" ' นอกกรม

Private Const CONST_COL_COUNT = 28
Private Const CONST_EFF_DATE = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_RATE_TYPE_NAME = 2
Private Const CONST_RENT_GROUP_CODE = 3
Private Const CONST_RENT_GROUP_NAME = 4
Private Const CONST_RATE_DOH_FLAG_NAME = 5
Private Const CONST_RENT_TYPE_NAME = 6
Private Const CONST_ORDER_NAME = 7
Private Const CONST_RATE01_AMT = 8
Private Const CONST_RATE02_AMT = 9
Private Const CONST_RATE03_AMT = 10
Private Const CONST_RATE04_AMT = 11
Private Const CONST_RATE05_AMT = 12
Private Const CONST_RATE06_AMT = 13
Private Const CONST_RATE07_AMT = 14
Private Const CONST_RATE08_AMT = 15
Private Const CONST_RATE09_AMT = 16
Private Const CONST_RATE10_AMT = 17
Private Const CONST_RATE11_AMT = 18
Private Const CONST_RATE12_AMT = 19
Private Const CONST_RATE13_AMT = 20
Private Const CONST_RATE14_AMT = 21
Private Const CONST_RATE15_AMT = 22
Private Const CONST_RATE16_AMT = 23
Private Const CONST_RATE17_AMT = 24
Private Const CONST_RATE18_AMT = 25
Private Const CONST_RATE19_AMT = 26
Private Const CONST_RATE20_AMT = 27

Private Const CONST_RATE_TYPE_A = "A" 'ทั้งหมด
Private Const CONST_RATE_TYPE_G = "G" 'ตามกลุ่มเครื่องจักรกล
Private Const CONST_RATE_TYPE_K = "K" 'ตามกลุ่มและยี่ห้อเครื่องจักรกล
Private Const CONST_RATE_TYPE_M = "M" 'ตามกลุ่ม, ยี่ห้อ, รุ่นและปีที่ผลิต
Private Const CONST_RATE_TYPE_D = "D" 'ตามหมายเลขเครื่องจักรกล

Private Const CONST_MODE_EQ_TYPE_CODE_1 = "1"
Private Const CONST_MODE_EQ_TYPE_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_1 = "1"
Private Const CONST_MODE_RENT_GROUP_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_3 = "3"

Private ColumnName() As String

Private Sub cboRateDoh_Click()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRateDoh_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRateDoh_LostFocus()
On Error GoTo ErrHandle
   Dim pRateDoh As String
   
   pRateDoh = ""
   pRateDoh = cboRateDoh.listindex
   
   If pRateDoh = "0" Then
      mRateDoh = ""
   ElseIf pRateDoh = "1" Then
      mRateDoh = CONST_RATE_DOH_I
   Else
      mRateDoh = CONST_RATE_DOH_O
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRateDoh_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cboRentType_Click()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRentType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cboRentType_LostFocus()
On Error GoTo ErrHandle
   Dim pRentType As Integer
   
   pRentType = 0

   pRentType = cboRentType.listindex

   If pRentType > 0 Then
      mRentTypeCode = mRentType(pRentType, 0)
   Else
      mRentTypeCode = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRentType_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRateTypeA_Click()
On Error GoTo ErrHandle

   Dim val As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mArray.Clear
   mGridEX.Rebind

   If chkRateTypeA.value = Checked Then
      mRateTypeA = CONST_RATE_TYPE_A
      val = Checked
      txtMfgYear.Enabled = True
      mskDohNo.Enabled = True
      cmdDohNo.Enabled = True
   Else
      val = Unchecked
      mRateTypeA = ""
      txtMfgYear.Enabled = False
      mskDohNo.Enabled = False
      cmdDohNo.Enabled = False
   End If
   
   chkRateTypeG.value = val
   chkRateTypeM.value = val
   chkRateTypeD.value = val
   chkRateTypeK.value = val
   
   Call checkEnableDohNo
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRateTypeA_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRateTypeG_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind

   If chkRateTypeG.value = Checked Then
      mRateTypeG = CONST_RATE_TYPE_G
      Call ValidateChkAll
   Else
      mRateTypeG = ""
      chkRateTypeA.value = vbUnchecked
   End If
   
   Call checkEnableDohNo
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRateTypeG_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRateTypeK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind

   If chkRateTypeK.value = Checked Then
      mRateTypeK = CONST_RATE_TYPE_K
      Call ValidateChkAll
   Else
      mRateTypeK = ""
      chkRateTypeA.value = vbUnchecked
   End If
   
   Call checkEnableDohNo
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRateTypeK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRateTypeM_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind

   If chkRateTypeM.value = Checked Then
      mRateTypeM = CONST_RATE_TYPE_M
      txtMfgYear.Enabled = True
      Call ValidateChkAll
   Else
      mRateTypeM = ""
      chkRateTypeA.value = vbUnchecked
      txtMfgYear.Text = ""
      txtMfgYear.Enabled = False
   End If
   
   Call checkEnableDohNo
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRateTypeM_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkRateTypeD_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind

   If chkRateTypeD.value = Checked Then
      mRateTypeD = CONST_RATE_TYPE_D
      mskDohNo.Enabled = True
      cmdDohNo.Enabled = True
      Call ValidateChkAll
   Else
      mRateTypeD = ""
      mDohNo = ""
      mskDohNo.Text = mFormatMachine
      mskDohNo.Enabled = False
      cmdDohNo.Enabled = False
      chkRateTypeA.value = vbUnchecked
   End If
   
   Call checkEnableDohNo
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkRateTypeD_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ValidateChkAll()
On Error GoTo ErrHandle
   
   If val(chkRateTypeD.value) > 0 And val(chkRateTypeG.value) > 0 And _
      val(chkRateTypeK.value) > 0 And val(chkRateTypeM.value) > 0 Then
      chkRateTypeA.value = vbChecked
   Else
      chkRateTypeA.value = vbUnchecked
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateChkAll")
   Err.Raise gErrhandler.LastErrNo, "ValidateChkAll", gErrhandler.LastErrMsg
End Sub

Private Sub checkEnableDohNo()
   On Error GoTo ErrHandle
   
   If chkRateTypeG.value = Checked Or chkRateTypeK.value = Checked Or chkRateTypeM.value = Checked Then
      mskDohNo.Text = mFormatMachine
      mskDohNo.Enabled = False
      cmdDohNo.Enabled = False
   ElseIf chkRateTypeD.value = Checked Then
      mskDohNo.Enabled = True
      cmdDohNo.Enabled = True
   Else
      mskDohNo.Text = mFormatMachine
      mskDohNo.Enabled = False
      cmdDohNo.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateChkAll")
   Err.Raise gErrhandler.LastErrNo, "ValidateChkAll", gErrhandler.LastErrMsg
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = True
      txtToFile.Text = ""
      txtToFile.Locked = True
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


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If


   If chkToFile.value Then

      Dim FileName As String
      FileName = Trim$(txtToFile.Text)

      If ExportFile.ExportFile(FileName, ColumnName, mArray) Then GoTo BEFORE_EXIT
      Call MsgBox("นำลง File เสร็จสิ้น", vbOKOnly, "แจ้งเตือน")

   End If
   
   
BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdSearch_Click
    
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

Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then mArray.Clear: mGridEX.Rebind: GoTo BEFORE_EXIT
   If Not LoadData Then mArray.Clear: mGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   cmdPrint.Enabled = True
   Frame3.Enabled = True
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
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

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName

   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = True
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   Call InitGrid
   Call initCombo

   mRateTypeA = CONST_RATE_TYPE_A
   
   txtMfgYear.Enabled = False
   mskDohNo.Enabled = False
   cmdDohNo.Enabled = False
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = True
   txtToFile.Locked = True
   chkToFile.value = False
   Frame2.Enabled = True
   Frame3.Enabled = True
      
   mskDohNo.Mask = GetDohMask
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mFormatMachine = gConstMachineFormat9
   Else
      mFormatMachine = gConstMachineFormat8
   End If
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   
'################# DISABLE RENT GROUP #############
   txtFromRentGroupCode.Text = ""
   txtFromRentGroupName.Text = ""
   txtToRentGroupCode.Text = ""
   txtToRentGroupName.Text = ""
   
   txtFromRentGroupCode.Enabled = False
   cmdFromRentGroupCode.Enabled = False
   txtToRentGroupCode.Enabled = False
   cmdToRentGroupCode.Enabled = False
'##################################################
   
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
   Set frmEMSS245 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initCombo()
On Error GoTo ErrHandle

   If Not LoadDataCbo_RentType(cboRentType, mRentType(), True, True) Then GoTo BEFORE_EXIT
   Call LoadRateDoh
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub LoadRateDoh()
Dim i As Integer
On Error Resume Next

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With cboRateDoh
      .Clear
      .AddItem "ทั้งหมด"
      .AddItem "ในกรม"
      .AddItem "นอกกรม"
   End With

End Sub



Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim i As Integer

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call Grid_Init_Default(GridEX1, False, False, True)
   ReDim ColumnName(CONST_COL_COUNT) As String


   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มใช้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทบัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มเครื่องจักรกล", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสค่าเช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 1", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 2", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 3", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 4", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 5", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 6", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 7", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 8", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 9", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 10", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 11", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 12", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 13", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 14", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 15", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 16", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 17", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 18", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 19", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 20", 1, jgexAlignRight)

         
   ColumnName(CONST_EFF_DATE) = "วันที่เริ่มใช้"  '0
   ColumnName(CONST_DOC_NO) = "เลขที่บัญชี"  '1
   ColumnName(CONST_RATE_TYPE_NAME) = "ประเภทบัญชี"  '2
   ColumnName(CONST_RENT_GROUP_CODE) = "รหัสกลุ่มเครื่องจักรกล"  '3
   ColumnName(CONST_RENT_GROUP_NAME) = "กลุ่มเครื่องจักรกล"  '4
   ColumnName(CONST_RATE_DOH_FLAG_NAME) = "รหัสค่าเช่า"  '5
   ColumnName(CONST_RENT_TYPE_NAME) = "ประเภทค่าเช่า"  '6
   ColumnName(CONST_RATE01_AMT - 1) = "ขั้นที่ 1"  '8
   ColumnName(CONST_RATE02_AMT - 1) = "ขั้นที่ 2"  '9
   ColumnName(CONST_RATE03_AMT - 1) = "ขั้นที่ 3"  '10
   ColumnName(CONST_RATE04_AMT - 1) = "ขั้นที่ 4"  '11
   ColumnName(CONST_RATE05_AMT - 1) = "ขั้นที่ 5"  '12
   ColumnName(CONST_RATE06_AMT - 1) = "ขั้นที่ 6"  '13
   ColumnName(CONST_RATE07_AMT - 1) = "ขั้นที่ 7"  '14
   ColumnName(CONST_RATE08_AMT - 1) = "ขั้นที่ 8"  '15
   ColumnName(CONST_RATE09_AMT - 1) = "ขั้นที่ 9"  '16
   ColumnName(CONST_RATE10_AMT - 1) = "ขั้นที่ 10"  '17
   ColumnName(CONST_RATE11_AMT - 1) = "ขั้นที่ 11"  '18
   ColumnName(CONST_RATE12_AMT - 1) = "ขั้นที่ 12"  '19
   ColumnName(CONST_RATE13_AMT - 1) = "ขั้นที่ 13"  '20
   ColumnName(CONST_RATE14_AMT - 1) = "ขั้นที่ 14"  '21
   ColumnName(CONST_RATE15_AMT - 1) = "ขั้นที่ 15"  '22
   ColumnName(CONST_RATE16_AMT - 1) = "ขั้นที่ 16"  '23
   ColumnName(CONST_RATE17_AMT - 1) = "ขั้นที่ 17"  '24
   ColumnName(CONST_RATE18_AMT - 1) = "ขั้นที่ 18"  '25
   ColumnName(CONST_RATE19_AMT - 1) = "ขั้นที่ 19"  '26
   ColumnName(CONST_RATE20_AMT - 1) = "ขั้นที่ 20"  '27
   
   m_TotalWidth = 17
   Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridEX1, mArray, , False)
   For i = 8 To 27
      GridEX1.Columns(i).Width = 1000
   Next i
   
   GridEX1.Columns(5).Width = 2500
   GridEX1.Columns(1).Width = 1125
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long, lngRowCount As Long, lngColCount As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim cls As clsPipeData

   Dim pEffDate As String
   Dim pRateTypeName As String: Dim pRentGroupCode As String
   Dim pRentGroupName As String: Dim pRateDohFlagName As String
   Dim pRentTypeName As String: Dim pOrderName As String
   Dim pDocNo As String
   
   Dim pRateTypeNameOld As String: Dim pRentGroupCodeOld As String
   Dim pRentGroupNameOld As String: Dim pRateDohFlagNameOld As String
   Dim pRentTypeNameOld As String: Dim pOrderNameOld As String
   Dim pDocNoOld As String
   
   Dim pRate01Amt As String: Dim pRate02Amt As String
   Dim pRate03Amt As String: Dim pRate04Amt As String
   Dim pRate05Amt As String: Dim pRate06Amt As String
   Dim pRate07Amt As String: Dim pRate08Amt As String
   Dim pRate09Amt As String: Dim pRate10Amt As String
   Dim pRate11Amt As String: Dim pRate12Amt As String
   Dim pRate13Amt As String: Dim pRate14Amt As String
   Dim pRate15Amt As String: Dim pRate16Amt As String
   Dim pRate17Amt As String: Dim pRate18Amt As String
   Dim pRate19Amt As String: Dim pRate20Amt As String
   
   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_SrhGenRate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   lngRowCount = val(sData)

   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_EFF_DATE, "EFF_DATE")
   Call cls.SetValue(CONST_RATE_TYPE_NAME, "RATE_TYPE_NAME")
   Call cls.SetValue(CONST_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(CONST_RATE_DOH_FLAG_NAME, "RATE_DOH_FLAG_NAME")
   
   Call cls.SetValue(CONST_RENT_TYPE_NAME, "RENT_TYPE_NAME")
   Call cls.SetValue(CONST_ORDER_NAME, "ORDER_NO")
   
   Call cls.SetValue(CONST_RATE01_AMT, "RATE01_AMT")
   Call cls.SetValue(CONST_RATE02_AMT, "RATE02_AMT")
   Call cls.SetValue(CONST_RATE03_AMT, "RATE03_AMT")
   Call cls.SetValue(CONST_RATE04_AMT, "RATE04_AMT")
   Call cls.SetValue(CONST_RATE05_AMT, "RATE05_AMT")
   Call cls.SetValue(CONST_RATE06_AMT, "RATE06_AMT")
   Call cls.SetValue(CONST_RATE07_AMT, "RATE07_AMT")
   Call cls.SetValue(CONST_RATE08_AMT, "RATE08_AMT")
   Call cls.SetValue(CONST_RATE09_AMT, "RATE09_AMT")
   Call cls.SetValue(CONST_RATE10_AMT, "RATE10_AMT")
   Call cls.SetValue(CONST_RATE11_AMT, "RATE11_AMT")
   Call cls.SetValue(CONST_RATE12_AMT, "RATE12_AMT")
   Call cls.SetValue(CONST_RATE13_AMT, "RATE13_AMT")
   Call cls.SetValue(CONST_RATE14_AMT, "RATE14_AMT")
   Call cls.SetValue(CONST_RATE15_AMT, "RATE15_AMT")
   Call cls.SetValue(CONST_RATE16_AMT, "RATE16_AMT")
   Call cls.SetValue(CONST_RATE17_AMT, "RATE17_AMT")
   Call cls.SetValue(CONST_RATE18_AMT, "RATE18_AMT")
   Call cls.SetValue(CONST_RATE19_AMT, "RATE19_AMT")
   Call cls.SetValue(CONST_RATE20_AMT, "RATE20_AMT")
   Call cls.SetValue(CONST_DOC_NO, "DOC_NO")
   
   For i = 0 To lngRowCount - 1
      ReDim pData(CONST_COL_COUNT - 1) As String
   
      pEffDate = cls.GetValue(CONST_EFF_DATE)
      
      pRateTypeName = cls.GetValue(CONST_RATE_TYPE_NAME)
      pRentGroupCode = cls.GetValue(CONST_RENT_GROUP_CODE)
      pRentGroupName = cls.GetValue(CONST_RENT_GROUP_NAME)
      pRateDohFlagName = cls.GetValue(CONST_RATE_DOH_FLAG_NAME)
      pDocNo = cls.GetValue(CONST_DOC_NO)
      pRentTypeName = cls.GetValue(CONST_RENT_TYPE_NAME)
      pOrderName = cls.GetValue(CONST_ORDER_NAME)
      
      pRate01Amt = cls.GetValue(CONST_RATE01_AMT)
      pRate02Amt = cls.GetValue(CONST_RATE02_AMT)
      pRate03Amt = cls.GetValue(CONST_RATE03_AMT)
      pRate04Amt = cls.GetValue(CONST_RATE04_AMT)
      pRate05Amt = cls.GetValue(CONST_RATE05_AMT)
      pRate06Amt = cls.GetValue(CONST_RATE06_AMT)
      pRate07Amt = cls.GetValue(CONST_RATE07_AMT)
      pRate08Amt = cls.GetValue(CONST_RATE08_AMT)
      pRate09Amt = cls.GetValue(CONST_RATE09_AMT)
      pRate10Amt = cls.GetValue(CONST_RATE10_AMT)
      pRate11Amt = cls.GetValue(CONST_RATE11_AMT)
      pRate12Amt = cls.GetValue(CONST_RATE12_AMT)
      pRate13Amt = cls.GetValue(CONST_RATE13_AMT)
      pRate14Amt = cls.GetValue(CONST_RATE14_AMT)
      pRate15Amt = cls.GetValue(CONST_RATE15_AMT)
      pRate16Amt = cls.GetValue(CONST_RATE16_AMT)
      pRate17Amt = cls.GetValue(CONST_RATE17_AMT)
      pRate18Amt = cls.GetValue(CONST_RATE18_AMT)
      pRate19Amt = cls.GetValue(CONST_RATE19_AMT)
      pRate20Amt = cls.GetValue(CONST_RATE20_AMT)
    
      If pRentGroupCodeOld <> pRentGroupCode Or _
         pRateDohFlagName <> pRateDohFlagNameOld Or pDocNo <> pDocNoOld Then

         pData(CONST_EFF_DATE) = ThaiDate(pEffDate, True)
         pData(CONST_DOC_NO) = pDocNo
         pData(CONST_RATE_TYPE_NAME) = pRateTypeName
         pData(CONST_RENT_GROUP_CODE) = pRentGroupCode
         pData(CONST_RENT_GROUP_NAME) = pRentGroupName
         pData(CONST_RATE_DOH_FLAG_NAME) = pRateDohFlagName
         
         pRateTypeNameOld = pRateTypeName
         pRentGroupCodeOld = pRentGroupCode
         pRentGroupNameOld = pRentGroupName
         pRateDohFlagNameOld = pRateDohFlagName
         pRateDohFlagNameOld = pRateDohFlagName
         pRentTypeNameOld = pRentTypeName
         pOrderNameOld = pOrderName
         pDocNoOld = pDocNo
      End If
      
      pData(CONST_RENT_TYPE_NAME) = pRentTypeName
      
      
      'pData(CONST_ORDER_NAME) = pOrderName
      pData(CONST_RATE01_AMT - 1) = IIf(pRate01Amt = "0", "", Format_Number(pRate01Amt))
      pData(CONST_RATE02_AMT - 1) = IIf(pRate02Amt = "0", "", Format_Number(pRate02Amt))
      pData(CONST_RATE03_AMT - 1) = IIf(pRate03Amt = "0", "", Format_Number(pRate03Amt))
      pData(CONST_RATE04_AMT - 1) = IIf(pRate04Amt = "0", "", Format_Number(pRate04Amt))
      pData(CONST_RATE05_AMT - 1) = IIf(pRate05Amt = "0", "", Format_Number(pRate05Amt))
      pData(CONST_RATE06_AMT - 1) = IIf(pRate06Amt = "0", "", Format_Number(pRate06Amt))
      pData(CONST_RATE07_AMT - 1) = IIf(pRate07Amt = "0", "", Format_Number(pRate07Amt))
      pData(CONST_RATE08_AMT - 1) = IIf(pRate08Amt = "0", "", Format_Number(pRate08Amt))
      pData(CONST_RATE09_AMT - 1) = IIf(pRate09Amt = "0", "", Format_Number(pRate09Amt))
      pData(CONST_RATE10_AMT - 1) = IIf(pRate10Amt = "0", "", Format_Number(pRate10Amt))
      pData(CONST_RATE11_AMT - 1) = IIf(pRate11Amt = "0", "", Format_Number(pRate11Amt))
      pData(CONST_RATE12_AMT - 1) = IIf(pRate12Amt = "0", "", Format_Number(pRate12Amt))
      pData(CONST_RATE13_AMT - 1) = IIf(pRate13Amt = "0", "", Format_Number(pRate13Amt))
      pData(CONST_RATE14_AMT - 1) = IIf(pRate04Amt = "0", "", Format_Number(pRate14Amt))
      pData(CONST_RATE15_AMT - 1) = IIf(pRate15Amt = "0", "", Format_Number(pRate15Amt))
      pData(CONST_RATE16_AMT - 1) = IIf(pRate16Amt = "0", "", Format_Number(pRate16Amt))
      pData(CONST_RATE17_AMT - 1) = IIf(pRate17Amt = "0", "", Format_Number(pRate17Amt))
      pData(CONST_RATE18_AMT - 1) = IIf(pRate18Amt = "0", "", Format_Number(pRate18Amt))
      pData(CONST_RATE19_AMT - 1) = IIf(pRate19Amt = "0", "", Format_Number(pRate19Amt))
      pData(CONST_RATE20_AMT - 1) = IIf(pRate20Amt = "0", "", Format_Number(pRate20Amt))
      
      mArray.Add pData
   Next i

   mGridEX.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim pBudgetEquipType As String
   Dim pEffDateFrom As String: Dim pEffDateTo As String
   Dim pEqTypeCodeFrom As String: Dim pEqTypeCodeTo As String
   Dim pRentGroupCodeFrom As String: Dim pRentGroupCodeTo As String
   Dim pRateDohFlag As String: Dim pRentTypeCode As String
   
   Dim pRateTypeA As String: Dim pRateTypeG As String
   Dim pRateTypeK As String: Dim pRateTypeM As String
   Dim pRateTypeD As String: Dim pBudgetYear As String
   Dim pDohNo As String: Dim pMfgYear As String
   
   Dim pformat As String
   
   AddVarData = False

   pBudgetEquipType = ""
   pEffDateFrom = ""
   pEffDateTo = ""
   pEqTypeCodeFrom = ""
   pEqTypeCodeTo = ""
   pRentGroupCodeFrom = ""
   pRentGroupCodeTo = ""
   pRateDohFlag = ""
   pRentTypeCode = ""
   
   pRateTypeA = ""
   pRateTypeG = ""
   pRateTypeK = ""
   pRateTypeM = ""
   pRateTypeD = ""
   pBudgetYear = ""
   pDohNo = ""
   pMfgYear = ""
   
   pformat = ""

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      pformat = gConstMachineFormat9
   Else 'นอกเงินทุน
      pformat = gConstMachineFormat8
   End If

   pBudgetEquipType = gCurrBudgetEquipType
   pBudgetYear = Trim$(txtBudgetYear.Text)
   
   If val(chkRateTypeA.value) > 0 Then
      mRateTypeA = CONST_RATE_TYPE_A
   Else
      mRateTypeA = ""
   End If
   
   If val(chkRateTypeG.value) > 0 Then
      mRateTypeG = CONST_RATE_TYPE_G
   Else
      mRateTypeG = ""
   End If
   If val(chkRateTypeK.value) > 0 Then
      mRateTypeK = CONST_RATE_TYPE_K
   Else
      mRateTypeK = ""
   End If
   If val(chkRateTypeM.value) > 0 Then
      mRateTypeM = CONST_RATE_TYPE_M
   Else
      mRateTypeM = ""
   End If
   If val(chkRateTypeD.value) > 0 Then
      mRateTypeD = CONST_RATE_TYPE_D
   Else
      mRateTypeD = ""
   End If
   
   pRateTypeA = mRateTypeA
   pRateTypeG = mRateTypeG
   pRateTypeK = mRateTypeK
   pRateTypeM = mRateTypeM
   pRateTypeD = mRateTypeD
   
   If Trim$(mskDate(0).Text) <> gConstMskDate Then pEffDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
   If Trim$(mskDate(1).Text) <> gConstMskDate Then pEffDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
   If Trim$(txtFromEqTypeCode.Text) <> "" Then pEqTypeCodeFrom = Trim$(txtFromEqTypeCode.Text)
   If Trim$(txtToEqTypeCode.Text) <> "" Then pEqTypeCodeTo = Trim$(txtToEqTypeCode.Text)
   If Trim$(txtFromRentGroupCode.Text) <> "" Then pRentGroupCodeFrom = Trim$(txtFromRentGroupCode.Text)
   If Trim$(txtToRentGroupCode.Text) <> "" Then pRentGroupCodeTo = Trim$(txtToRentGroupCode.Text)
   If Trim$(cboRateDoh.Text) <> "" Then pRateDohFlag = mRateDoh
   If Trim$(cboRentType.Text) <> "" Then pRentTypeCode = mRentTypeCode
   If Trim$(mskDohNo.Text) <> pformat Then pDohNo = Format_Machine(Trim$(mskDohNo.Text), False)
   If Trim$(txtMfgYear.Text) <> "" Then pMfgYear = Trim$(txtMfgYear.Text)
   
'   'Dim dohID As String
'   If Not LoadDataMskDoh_id(mskDohNo, lblDohNo.Caption, , pRentGroupCodeFrom, , pEqTypeCodeFrom) Then
'      GoTo BEFORE_EXIT
'   End If
   
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT

   If Trim$(pRateTypeA) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_TYPE_A", pRateTypeA) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRateTypeG) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_TYPE_G", pRateTypeG) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRateTypeK) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_TYPE_K", pRateTypeK) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRateTypeM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_TYPE_M", pRateTypeM) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRateTypeD) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_TYPE_D", pRateTypeD) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pEffDateFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EFF_DATE_FROM", pEffDateFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pEffDateTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EFF_DATE_TO", pEffDateTo) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pEqTypeCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", pEqTypeCodeFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pEqTypeCodeTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", pEqTypeCodeTo) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pRentGroupCodeFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE_FR", pRentGroupCodeFrom) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pRentGroupCodeTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE_TO", pRentGroupCodeTo) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pRateDohFlag) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RATE_DOH_FLAG", pRateDohFlag) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pRentTypeCode) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_TYPE_CODE", pRentTypeCode) Then GoTo BEFORE_EXIT
   End If

   If Trim$(pDohNo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", pDohNo) Then GoTo BEFORE_EXIT
   End If
   If Trim$(pMfgYear) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MFG_YEAR", pMfgYear) Then GoTo BEFORE_EXIT
   End If

   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
   Dim sFormat As String

   Validate_Data = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If chkRateTypeA.value = Unchecked And chkRateTypeG.value = Unchecked And _
      chkRateTypeK.value = Unchecked And chkRateTypeM.value = Unchecked And _
      chkRateTypeD.value = Unchecked Then
      Call GetResMsg(0, GetMsg(Require_Check_InGrid, lblRateType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If chkRateTypeA.Enabled Then chkRateTypeA.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtToEqTypeCode.Text) = "" Then txtToEqTypeCode.Text = Trim$(txtFromEqTypeCode.Text)
   If Trim$(txtToRentGroupCode.Text) = "" Then txtToRentGroupCode.Text = Trim$(txtFromRentGroupCode.Text)

   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(Len(txtBudgetYear.Text)) < 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
           
   If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtToEqTypeCode.Text) <> "" Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      
      If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
         Call validateTextBoxRenderGroup(False) 'ENABLE
      Else
         Call validateTextBoxRenderGroup(True) 'DISABLE
      End If
      
      If Trim$(txtFromRentGroupCode.Text) <> "" And Trim$(txtToRentGroupCode.Text) <> "" Then
         If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then GoTo BEFORE_EXIT
         If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_3) Then GoTo BEFORE_EXIT
      End If
   End If
      
   If Not Validate_Date(mskDate(0).Text, False, , lblEffDateFrom.Caption, , False) Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(1).Text, False, , lblEffDateFrom.Caption & "(" & lblEffDateTo.Caption & ")", , False) Then
      mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) <> gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEffDateFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If

   If Not CheckPartTypeFromTo(txtFromEqTypeCode.Text, txtToEqTypeCode.Text, "รหัสเครื่องจักรกลจาก", "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckPartTypeFromTo(txtFromRentGroupCode.Text, txtToRentGroupCode.Text, "กลุ่มเครื่องจักรกลจาก", "กลุ่มเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เริ่มใช้จาก", "ถึง") Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function



Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If


End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

' *********************************** EQ_TYPE **********************************
Private Sub txtFromEqTypeCode_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind

   txtFromEqTypeName.Text = ""
   txtFromRentGroupCode.Text = ""
   txtFromRentGroupName.Text = ""
   txtToRentGroupCode.Text = ""
   txtToRentGroupName.Text = ""
   
   If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False) 'ENABLE
   ElseIf Trim$(txtFromEqTypeCode.Text) <> Trim$(txtToEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(True) 'DISABLE
   ElseIf Trim$(txtFromEqTypeCode.Text) <> "" Then
      Call validateTextBoxRenderGroup(False) 'ENABLE
   Else
      Call validateTextBoxRenderGroup(True) 'DISABLE
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub validateTextBoxRenderGroup(ByVal sFlagRender As Boolean)
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   
   If sFlagRender Then
      If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtToEqTypeCode.Text) <> "" Then
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
         txtFromRentGroupCode.Enabled = False
         cmdFromRentGroupCode.Enabled = False
         txtToRentGroupCode.Enabled = False
         cmdToRentGroupCode.Enabled = False
      Else
         txtFromRentGroupCode.Enabled = True
         cmdFromRentGroupCode.Enabled = True
         txtToRentGroupCode.Enabled = True
         cmdToRentGroupCode.Enabled = True
      End If
   Else
      txtFromRentGroupCode.Enabled = True
      cmdFromRentGroupCode.Enabled = True
      txtToRentGroupCode.Enabled = True
      cmdToRentGroupCode.Enabled = True
   End If
   
BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "validateTextBoxRenderGroup")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtFromEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtFromEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
'      Call validateTextBoxRenderGroup(True)
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateEqTypeCode = False

   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then

      If txtFromEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtFromEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeFrom.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtFromEqTypeCode.Text) Or Len(Trim$(txtFromEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEqTypeFrom.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      If txtToEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtToEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeTo.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToEqTypeCode.Text) Or Len(Trim$(txtToEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEqTypeTo.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   ValidateEqTypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

   LoadDataEqTypeCode = False
   
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      sID = Trim$(txtFromEqTypeCode.Text)
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      sID = Trim$(txtToEqTypeCode.Text)
   End If
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblEqTypeFrom.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      txtFromEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      txtToEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   End If
   
   LoadDataEqTypeCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEqTypeCode", gErrhandler.LastErrMsg
End Function


Private Sub txtMfgYear_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMfgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtToEqTypeCode_Change()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
   
   txtToEqTypeName.Text = ""
   If Trim$(txtFromEqTypeCode.Text) <> Trim$(txtToEqTypeCode.Text) Then
      txtToRentGroupCode.Text = ""
      txtToRentGroupName.Text = ""
   End If
   
   If Trim$(txtToEqTypeCode.Text) = "" Then Call validateTextBoxRenderGroup(False) 'ENABLE
   
   If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False) 'ENABLE
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtToEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      Call validateTextBoxRenderGroup(True)
   End If
   
   If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False)
   
      GoTo BEFORE_EXIT
   End If
                
   Call validateTextBoxRenderGroup(True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFromEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtFromEqTypeCode.Text = frm.gId
         txtFromEqTypeName.Text = frm.gDesc
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
         
         If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(False) 'ENABLE
         ElseIf Trim$(txtFromEqTypeCode.Text) <> Trim$(txtToEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(True) 'DISABLE
         ElseIf Trim$(txtFromEqTypeCode.Text) <> "" Then
            Call validateTextBoxRenderGroup(False) 'ENABLE
         Else
            Call validateTextBoxRenderGroup(True) 'DISABLE
         End If
         
      End If
   End If
   mLock.UnlockUI: If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtToEqTypeCode.Text = frm.gId
         txtToEqTypeName.Text = frm.gDesc
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
         
         If Trim$(txtToEqTypeCode.Text) = "" Then Call validateTextBoxRenderGroup(False) 'ENABLE
   
         If Trim$(txtToEqTypeCode.Text) = Trim$(txtFromEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(False) 'ENABLE
         End If
      End If
   End If
   mLock.UnlockUI: If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFromRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RentGroupSearch(ByVal pMode As String)
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtFromEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            txtFromRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtFromRentGroupName.Text = frm.RENT_GROUP_NAME
         End If
      End If
      mLock.UnlockUI: If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
   
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtFromEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            txtToRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtToRentGroupName.Text = frm.RENT_GROUP_NAME
         End If
      End If
      mLock.UnlockUI: If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
   
   End If
   
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RentGroupSearch")
   Err.Raise gErrhandler.LastErrNo, "RentGroupSearch", gErrhandler.LastErrMsg
End Sub






' ************************************ RENT_GROUP *********************************
Private Sub txtFromRentGroupCode_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind

   txtFromRentGroupName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtFromRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtFromRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtFromRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT

   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_1):   GoTo BEFORE_EXIT
      If Not CheckKeyDown_Permission(cmdFromRentGroupCode.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then Call ClearField_NonClear_Rentgroup(CONST_MODE_RENT_GROUP_CODE_1):    GoTo BEFORE_EXIT

   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateRentGroup = False
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Or pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
   
   If Trim$(txtFromRentGroupCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtFromRentGroupCode.Text) Or Len(Trim$(txtFromRentGroupCode.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblFrRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Trim$(txtToRentGroupCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblToRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToRentGroupCode.Text) Or Len(Trim$(txtToRentGroupCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblToRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If


   End If

   If Not LoadDataRentGroup(pMode) Then GoTo BEFORE_EXIT

   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateRentGroup", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sEqTypeCode As String
Dim sRentGroupCode As String
Dim sStatus As String
Dim sOk As String
Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRentGroup = False

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtFromRentGroupCode.Text)
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtToRentGroupCode.Text)
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtToRentGroupCode.Text)
   End If

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRentGroupCode) Then GoTo BEFORE_EXIT
   
   'Call Service
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblFrRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      txtFromRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Or pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
      txtToRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   End If
   
   LoadDataRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRentGroup")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRentGroup", gErrhandler.LastErrMsg
End Function




Private Sub txtToRentGroupCode_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind

   txtToRentGroupName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtToRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_3) Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub ClearField_NonClear_EqTypeCode(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_EqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_EqTypeCode", gErrhandler.LastErrMsg
End Sub


Private Sub ClearField_NonClear_Rentgroup(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtFromEqTypeCode.Name Then
               If obj.Name <> txtFromEqTypeName.Name Then
                  If obj.Name <> txtFromRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listindex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
      'If Not mFromLoad Then mLock.UnlockUI: If txtFromRentGroupCode.enabled Then txtFromRentGroupCode(0).SetFocus

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtToEqTypeCode.Name Then
               If obj.Name <> txtToEqTypeName.Name Then
                  If obj.Name <> txtToRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listindex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
      'If Not mFromLoad Then mLock.UnlockUI: If txtToRentGroupCode.enabled Then txtToRentGroupCode(1).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Rentgroup")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Rentgroup", gErrhandler.LastErrMsg
End Sub




' ***************************** DOH_NO ****************************
Private Sub mskDohNo_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   'mDOH_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDohNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDohNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDohNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mskDohNo.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not GetDataintomskDohNo Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetDataintomskDohNo() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sDOH_ID As String

   GetDataintomskDohNo = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If

   If mskDohNo.Text = sFormat Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If Not LoadDataMskDoh_id(mskDohNo, lblDohNo.Caption, sDOH_ID) Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   'mDOH_ID = Trim$(sDOH_ID)

   GetDataintomskDohNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintomskDohNo")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDohNo", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False

   If Not Validate_MskMachine(mskDohNo, True, lblDohNo.Caption) Then
      mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
      mDohNo = frm.DOH_NO
      mskDohNo.Text = mDohNo
      
      If Not GetDataintomskDohNo Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI: If mskDohNo.Enabled Then mskDohNo.SetFocus
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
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

   Call ClearField
   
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

Private Sub ClearField()
On Error GoTo ErrHandle
   Dim obj As control
   Dim sFormat As String
            
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

   chkRateTypeA.value = Unchecked
   chkRateTypeG.value = Unchecked
   chkRateTypeK.value = Unchecked
   chkRateTypeM.value = Unchecked
   chkRateTypeD.value = Unchecked

   mRateTypeA = CONST_RATE_TYPE_A
   mRateTypeG = ""
   mRateTypeK = ""
   mRateTypeM = ""
   mRateTypeD = ""

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskDohNo.Text = sFormat
   
   cboRateDoh.listindex = 0
   mRateDoh = ""
   
   cboRentType.listindex = 0
   mRentTypeCode = ""
   
   mskDohNo.Text = sFormat
   mDohNo = ""
   
   mArray.Clear
   mGridEX.Rebind
'   mORG_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
   Call checkEnableDohNo
   
   mLock.UnlockUI: If chkRateTypeA.Enabled Then chkRateTypeA.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
