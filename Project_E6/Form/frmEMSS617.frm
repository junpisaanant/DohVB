VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS617 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7485
   ClientLeft      =   135
   ClientTop       =   2595
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1620
      TabIndex        =   35
      Top             =   6480
      Width           =   6045
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   24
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5460
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   23
         Top             =   210
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   435
      Left            =   180
      TabIndex        =   22
      Top             =   6570
      Width           =   1395
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10095
      TabIndex        =   26
      Top             =   6570
      Width           =   1395
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "สืบค้นการจัดซื้อพัสดุเพื่อ Stock"
      Height          =   6465
      Left            =   60
      TabIndex        =   27
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2190
         Left            =   90
         TabIndex        =   28
         Top             =   15
         Width           =   11460
         Begin VB.CommandButton cmdBuyOrgFrom 
            Caption         =   "..."
            Height          =   300
            Left            =   2430
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   660
            Width           =   315
         End
         Begin VB.CommandButton cmdBuyOrgTo 
            Caption         =   "..."
            Height          =   300
            Left            =   6600
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   660
            Width           =   315
         End
         Begin VB.CommandButton cmdOrgIdTo 
            Caption         =   "..."
            Height          =   300
            Left            =   6600
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   285
            Width           =   315
         End
         Begin VB.ComboBox cboPayStatus 
            Height          =   315
            Left            =   4680
            TabIndex        =   17
            Top             =   1770
            Width           =   1575
         End
         Begin VB.ComboBox cboOption 
            Height          =   315
            Left            =   7980
            TabIndex        =   18
            Top             =   1770
            Width           =   2160
         End
         Begin VB.CommandButton cmdDate 
            Height          =   330
            Index           =   1
            Left            =   9075
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   330
            Index           =   0
            Left            =   5760
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   1020
            Width           =   375
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1740
            TabIndex        =   16
            Top             =   1770
            Width           =   1695
         End
         Begin VB.CommandButton cmdOrgID 
            Caption         =   "..."
            Height          =   300
            Left            =   2430
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   285
            Width           =   315
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   435
            Left            =   9840
            TabIndex        =   19
            Top             =   285
            Width           =   1395
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   435
            Left            =   9840
            TabIndex        =   20
            Top             =   765
            Width           =   1395
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   30
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   29
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2790
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   285
            Width           =   2430
            _ExtentX        =   4286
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
         Begin EMS.SmartTextBox txtF101_No 
            Height          =   315
            Left            =   1755
            TabIndex        =   13
            Top             =   1395
            Width           =   1650
            _ExtentX        =   2910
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
         Begin EMS.SmartTextBox txtF128_No 
            Height          =   315
            Left            =   4680
            TabIndex        =   14
            Top             =   1395
            Width           =   1650
            _ExtentX        =   2910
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Left            =   1740
            TabIndex        =   0
            Top             =   285
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4665
            TabIndex        =   9
            Top             =   1020
            Width           =   1065
            _ExtentX        =   1879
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
            Left            =   7980
            TabIndex        =   11
            Top             =   1020
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF104_No 
            Height          =   315
            Left            =   1755
            TabIndex        =   8
            Top             =   1020
            Width           =   1650
            _ExtentX        =   2910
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
         Begin EMS.SmartTextBox txtF020 
            Height          =   315
            Left            =   7980
            TabIndex        =   15
            Top             =   1395
            Width           =   1650
            _ExtentX        =   2910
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
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   6960
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   285
            Width           =   2430
            _ExtentX        =   4286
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
         Begin MSMask.MaskEdBox mskOrgCodeTo 
            Height          =   300
            Left            =   5910
            TabIndex        =   2
            Top             =   285
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBuyOrgNameFrom 
            Height          =   315
            Left            =   2790
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   660
            Width           =   2430
            _ExtentX        =   4286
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
         Begin MSMask.MaskEdBox mskBuyOrgCodeFrom 
            Height          =   300
            Left            =   1740
            TabIndex        =   4
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBuyOrgNameTo 
            Height          =   315
            Left            =   6960
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   660
            Width           =   2430
            _ExtentX        =   4286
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
         Begin MSMask.MaskEdBox mskBuyOrgCodeTo 
            Height          =   300
            Left            =   5910
            TabIndex        =   6
            Top             =   660
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลผู้ซื้อ จาก"
            ForeColor       =   &H00000000&
            Height          =   435
            Left            =   0
            TabIndex        =   48
            Top             =   600
            Width           =   1695
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5625
            TabIndex        =   47
            Top             =   660
            Width           =   180
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5610
            TabIndex        =   44
            Top             =   285
            Width           =   180
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.20"
            Height          =   195
            Left            =   7155
            TabIndex        =   42
            Top             =   1395
            Width           =   750
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะการจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3630
            TabIndex        =   41
            Top             =   1770
            Width           =   1005
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบเบิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   840
            TabIndex        =   40
            Top             =   1020
            Width           =   840
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการขอซื้อ/จ้าง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6390
            TabIndex        =   39
            Top             =   1770
            Width           =   1515
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7725
            TabIndex        =   38
            Top             =   1020
            Width           =   180
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3915
            TabIndex        =   37
            Top             =   1020
            Width           =   720
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   36
            Top             =   1770
            Width           =   990
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3765
            TabIndex        =   34
            Top             =   1395
            Width           =   870
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   825
            TabIndex        =   33
            Top             =   1395
            Width           =   855
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   32
            Top             =   285
            Width           =   1575
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4125
         Left            =   90
         TabIndex        =   21
         Top             =   2295
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   7276
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS617.frx":0000
         FormatStyle(2)  =   "frmEMSS617.frx":015C
         FormatStyle(3)  =   "frmEMSS617.frx":020C
         FormatStyle(4)  =   "frmEMSS617.frx":02C0
         FormatStyle(5)  =   "frmEMSS617.frx":0398
         FormatStyle(6)  =   "frmEMSS617.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS617.frx":0530
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7710
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS617"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private mGridEX As CGridEX
Private MArray As CgrdArray
Private mClsReport As ClsReport

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSS617"
Private Const TITLE_NAME = "สืบค้นการจัดซื้อพัสดุเพื่อ Stock"
Private Const SCREEN_ID = "EMSS617"

Private Const CONST_COL_COUNT = 25
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_BUY_ORG_ID = 3
Private Const CONST_BUY_ORG_CODE = 4
Private Const CONST_BUY_ORG_NAME = 5
Private Const CONST_F104_ID = 6
Private Const CONST_F104_NO = 7
Private Const CONST_F104_DATE = 8
Private Const CONST_F020_ID = 9
Private Const CONST_F020_NO = 10
Private Const CONST_F020_DATE = 11
Private Const CONST_F101_ID = 12
Private Const CONST_F101_NO = 13
Private Const CONST_F101_DATE = 14

Private Const CONST_F101_PRICE = 15
Private Const CONST_F122_NO = 16
Private Const CONST_F122_DATE = 17

Private Const CONST_F128_ID = 18
Private Const CONST_F128_NO = 19
Private Const CONST_F128_DATE = 20
Private Const CONST_F128_PRICE = 21
Private Const CONST_CONSIGNEE_DATE = 22
Private Const CONST_PAY_DATE = 23
Private Const CONST_STOCK_TYPE = 24

Private Const REQ_STATUS_O = "รอดำเนินการ"
Private Const REQ_STATUS_V = "ขอเบิกข้ามศูนย์เครื่องจักรกล"
Private Const REQ_STATUS_R = "ขออนุมัติวงเงิน"
Private Const REQ_STATUS_Q = "เปรียบเทียบราคา"
Private Const REQ_STATUS_A = "อนุมัติจัดซื้อ/จ้าง"
Private Const REQ_STATUS_C = "ตรวจรับแล้ว"
Private Const TOTAL_STATUS = "ทั้งหมด"

Private Const PAY_STATUS_Y = "จ่ายครบ"
Private Const PAY_STATUS_N = "จ่ายไม่ครบ"


Private Const OPTION_Y = "เบิกภายในศูนย์เครื่องจักรกล"
Private Const OPTION_N = "เบิกข้ามศูนย์เครื่องจักรกล"
Private Const OPTION_A = "ทั้งหมด"

Private mConstMachineFormat As String
Private BUDGET_EQUIP_TYPE As String
Private Org_Code As String
Private ORG_CODE_TO As String

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUY_ORG_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUY_ORG_CODE", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้ซื้อ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F101_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำใบเบิก", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F020_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.20", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำ พ.20", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F101", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-01", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำ พ.1-01", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา พ.1-01", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-22", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-22", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F128", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำ พ.1-28", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา พ.1-28", 4, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการขอ", 3, jgexAlignLeft)
   m_TotalWidth = 30
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call MArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, MArray, , True)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub cmdORGBrowse_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdORGBrowse_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOption_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboPayStatus_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPayStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
      cmdToFile.Enabled = False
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

Private Sub cmdBuyOrgFrom_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   sData = frm.gORG_CODE & frm.gORG_SUBCODE
   mskBuyOrgCodeFrom.Text = Format_OrgAddress(sData)
   txtBuyOrgNameFrom.Text = frm.gORG_NAME
   
   mLock.UnlockUI
   If mskBuyOrgCodeFrom.Enabled Then
      mskBuyOrgCodeFrom.SetFocus
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBuyOrgFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBuyOrgTo_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   sData = frm.gORG_CODE & frm.gORG_SUBCODE
   mskBuyOrgCodeTo.Text = Format_OrgAddress(sData)
   txtBuyOrgNameTo.Text = frm.gORG_NAME
   
   mLock.UnlockUI
   If mskBuyOrgCodeTo.Enabled Then
      mskBuyOrgCodeTo.SetFocus
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBuyOrgTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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
   Call ClearGrid
   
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

Private Sub cmdOrgID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      Org_Code = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgCode.Text = Format_OrgAddress(sData)
      txtOrgName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   mskOrgCode.SetFocus
   Unload frm
         
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgIDTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      ORG_CODE_TO = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgCodeTo.Text = Format_OrgAddress(sData)
      txtOrgNameTo.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   mskOrgCode.SetFocus
   Unload frm
         
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgIdTo_Click")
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

   Dim Errcode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS617

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = MArray
   If chkToFile.value Then
      '''' Edit ''''
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      ''''''''''''''
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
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

   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      MArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
 
   If Not LoadData Then
      MArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   Else
      cmdToFile.Enabled = False
      cmdPrint.Enabled = True
      Frame3.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   Call SelectFile
'   DoEvents
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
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

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   Set mGridEX = New CGridEX
   Set MArray = New CgrdArray
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   Call initGrid
   Call LoadOption
   Call LoadStatus
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   mskOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
      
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

Private Sub LoadStatus()
On Error GoTo ErrHandle

   With cboStatus
      .Clear
      '.AddItem REQ_STATUS_O
      '.AddItem REQ_STATUS_V
      .AddItem REQ_STATUS_R
      '.AddItem REQ_STATUS_Q
      .AddItem REQ_STATUS_A
      .AddItem REQ_STATUS_C
      .AddItem TOTAL_STATUS
      .listindex = 3
   End With

   With cboPayStatus
        .AddItem PAY_STATUS_Y
        .AddItem PAY_STATUS_N
        .AddItem TOTAL_STATUS
        .listindex = 2
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadStatus", gErrhandler.LastErrMsg
End Sub

Private Sub LoadOption()
On Error GoTo ErrHandle

   With cboOption
      .Clear
      .AddItem OPTION_Y
      .AddItem OPTION_N
      .AddItem OPTION_A
      .listindex = 2
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadOption")
   Err.Raise gErrhandler.LastErrNo, "LoadOption", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set MArray = Nothing
   Set frmEMSS617 = Nothing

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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   
   Dim sF101_NO As String
   Dim sF101_NO_LIKE As String
   Dim sF104_NO As String
   Dim sF104_NO_LIKE As String
   Dim sF128_NO As String
   Dim sF128_NO_LIKE As String
   Dim sF020_no As String
   Dim sF020_NO_LIKE As String
   Dim sBuyOrgCodeFrom As String
   Dim sBuyOrgCodeTo As String
   
   Dim pData() As String
   Dim strTEMP As String
   Dim i As Long, RowCnt As Long
   Dim lRows As Long, lCols As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
            
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   
   sF101_NO = ReplaceStarWithPercent(Trim$(txtf101_no.Text), sF101_NO_LIKE)
   sF104_NO = ReplaceStarWithPercent(Trim$(txtF104_no.Text), sF104_NO_LIKE)
   sF128_NO = ReplaceStarWithPercent(Trim$(txtF128_NO.Text), sF128_NO_LIKE)
   sF020_no = ReplaceStarWithPercent(Trim$(txtF020.Text), sF020_NO_LIKE)
   
   
   Org_Code = Replace(mskOrgCode.Text, "-", "")
   ORG_CODE_TO = Replace(mskOrgCodeTo.Text, "-", "")
   sBuyOrgCodeFrom = IIf(mskBuyOrgCodeFrom.Text = gConstOrgFormat, "", Format_Org(mskBuyOrgCodeFrom.Text, False))
   sBuyOrgCodeTo = IIf(mskBuyOrgCodeTo.Text = gConstOrgFormat, "", Format_Org(mskBuyOrgCodeTo.Text, False))

   If Trim$(txtOrgName.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_ORG_CODE", Org_Code) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgNameTo.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TO_ORG_CODE", ORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "FROM_BUY_ORG_CODE", sBuyOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_BUY_ORG_CODE", sBuyOrgCodeTo) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtf101_no.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F101_NO", sF101_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtF104_no.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F104_NO", sF104_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtF128_NO.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F128_NO", sF128_NO) Then GoTo BEFORE_EXIT
   End If
         
   If Len(Trim$(txtF020.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F020_NO", sF020_no) Then GoTo BEFORE_EXIT
   End If
   
   If Len(BUDGET_EQUIP_TYPE) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "F128_NO_LIKE", sF128_NO_LIKE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_NO_LIKE", sF101_NO_LIKE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F104_NO_LIKE", sF104_NO_LIKE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F020_NO_LIKE", sF020_NO_LIKE) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate(1).Text))) Then GoTo BEFORE_EXIT
   ElseIf mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate(0).Text))) Then GoTo BEFORE_EXIT
   End If
      
   Select Case cboOption.Text
     Case OPTION_A: If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "A") Then GoTo BEFORE_EXIT
     Case OPTION_N: If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT
     Case OPTION_Y: If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "Y") Then GoTo BEFORE_EXIT
     Case Else: GoTo BEFORE_EXIT
   End Select
   Select Case cboPayStatus.Text
     Case PAY_STATUS_Y: If Not SASDAddVar(gSASc, pSASD, "FLAG_PARTIAL_REC", "N") Then GoTo BEFORE_EXIT
     Case PAY_STATUS_N: If Not SASDAddVar(gSASc, pSASD, "FLAG_PARTIAL_REC", "Y") Then GoTo BEFORE_EXIT
     Case TOTAL_STATUS:
     Case Else: GoTo BEFORE_EXIT
   End Select
   
   Select Case cboStatus.Text
      Case REQ_STATUS_O: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "O") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_V: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "V") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_R: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "R") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_Q: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "Q") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_A: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "A") Then GoTo BEFORE_EXIT
      Case REQ_STATUS_C: If Not SASDAddVar(gSASc, pSASD, "REQ_STATUS", "C") Then GoTo BEFORE_EXIT
      Case TOTAL_STATUS: '
      Case Else: GoTo BEFORE_EXIT
   End Select

   If Not CallService(gSASc, "E6_SrhStock", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then
      blnFlagOverLimitRows = True
      
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      MsgBox "ไม่สามารถแสดงข้อมูลได้ เนื่องจาก" & vbNewLine & "สืบค้นได้เฉพาะศูนย์เครื่องจักรกลภายใต้สายบังคับบัญชา" & vbNewLine & "และศูนย์เครื่องจักรกลตนเองเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   MArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCnt = val(sData)
   
   ReDim pData(CONST_COL_COUNT - 1) As String

     
   For lRows = 0 To RowCnt - 1
      lCols = 1
      sData = SASDGetValue_Array(gSASc, rcode, "RECORD", lRows)
      
      pData(CONST_ORG_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, bEOF)
      
      pData(CONST_BUY_ORG_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_BUY_ORG_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_BUY_ORG_NAME) = GetParam(sData, lCols, bEOF)
      
      pData(CONST_F104_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F104_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F104_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONST_F020_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F020_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F020_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONST_F101_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F101_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F101_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
            
      pData(CONST_F128_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_F128_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F128_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONST_CONSIGNEE_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      pData(CONST_PAY_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      If pData(CONST_F101_ID) <> "" Then
         pData(CONST_F101_PRICE) = Format_Number(GetParam(sData, lCols, bEOF))
      Else
         pData(CONST_F101_PRICE) = Format_Number(GetParam(sData, lCols, bEOF), , , True)
      End If
      If pData(CONST_F128_ID) <> "" Then
         pData(CONST_F128_PRICE) = Format_Number(GetParam(sData, lCols, bEOF))
      Else
         pData(CONST_F128_PRICE) = Format_Number(GetParam(sData, lCols, bEOF), , , True)
      End If
      pData(CONST_F122_NO) = GetParam(sData, lCols, bEOF)
      pData(CONST_F122_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      strTEMP = GetParam(sData, lCols, bEOF)
      
      If strTEMP = "1" Then
         pData(CONST_STOCK_TYPE) = "เพื่อเข้าคลัง"
      ElseIf strTEMP = "2" Then
         pData(CONST_STOCK_TYPE) = "เพื่อเข้าโรงงาน"
      End If
      
      MArray.Add pData
'      If bEOF Then Exit For
   Next lRows
      
   mGridEX.Rebind
   
   LoadData = True

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
Dim sOrgCode As String, sOrgSubCode As String

On Error GoTo ErrHandle

   Dim sCompare As Long
   
   ValidateData = False

'   If (Trim$(txtOrgName.Text) = "" And Trim$(txtF104_No.Text) = "" And Trim$(txtF101_No.Text) = "" And _
'         Trim$(txtF128_No.Text) = "" And Trim$(txtOrgNameTo.Text) = "" And Trim$(txtF020.Text) = "" And _
'         Trim$(cboPayStatus.Text) = TOTAL_STATUS And Trim$(cboStatus.Text) = TOTAL_STATUS And _
'         Trim$(cboOption.Text) = OPTION_A And mskDate(0).Text = gConstMskDate) Then
'      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      mskOrgCode.SetFocus
'      GoTo BEFORE_EXIT
'   End If
      
'   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
'      If Trim$(mskOrgCode.Text) = gConstOrgFormat Then
'         Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'          mLock.UnlockUI
'          mskOrgCode.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If txtOrgName.Text = "" Then
      If mskOrgCode.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(mskOrgCode.Text, sOrgCode, sOrgSubCode)
         mskOrgCode.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCode, True, "รหัสศูนย์เครื่องจักรกล จาก") Then
            mLock.UnlockUI
            If mskOrgCode.Enabled Then mskOrgCode.SetFocus
            GoTo BEFORE_EXIT
         Else
         If Not GetOrg_ID(mskOrgCode, "รหัสศูนย์เครื่องจักรกล จาก", txtOrgName) Then
               mLock.UnlockUI
               If mskOrgCode.Enabled Then mskOrgCode.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If
       
   If txtOrgNameTo.Text = "" Then
      If mskOrgCodeTo.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(mskOrgCodeTo.Text, sOrgCode, sOrgSubCode)
         mskOrgCodeTo.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCodeTo, True, "รหัสศูนย์เครื่องจักรกล ถึง") Then
            mLock.UnlockUI
            If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCodeTo, "รหัสศูนย์เครื่องจักรกล ถึง", txtOrgNameTo) Then
               mLock.UnlockUI
               If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      ElseIf mskOrgCode.Text <> gConstOrgAddressFormat Then
         mskOrgCodeTo.Text = mskOrgCode.Text
         If Not GetOrg_ID(mskOrgCodeTo, "รหัสศูนย์เครื่องจักรกล ถึง", txtOrgNameTo) Then
            mLock.UnlockUI
            If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If Not modUtil.CheckOrgFromTo(mskOrgCode.Text, mskOrgCodeTo.Text, " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskBuyOrgCodeFrom.Text <> gConstOrgFormat Then
      If Not Validate_Org(mskBuyOrgCodeFrom, True, "รหัสศูนย์เครื่องจักรกลผู้ซื้อ") Then
         mLock.UnlockUI
         If mskBuyOrgCodeFrom.Enabled Then
            mskBuyOrgCodeFrom.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not GetOrg_ID(mskBuyOrgCodeFrom, "รหัสศูนย์เครื่องจักรกลผู้ซื้อ", txtBuyOrgNameFrom) Then
         mLock.UnlockUI
         If mskBuyOrgCodeFrom.Enabled Then
            mskBuyOrgCodeFrom.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskBuyOrgCodeTo.Text <> gConstOrgFormat Then
      If Not Validate_Org(mskBuyOrgCodeTo, True, "รหัสศูนย์เครื่องจักรกลผู้ซื้อ ถึง") Then
         mLock.UnlockUI
         If mskBuyOrgCodeTo.Enabled Then
            mskBuyOrgCodeTo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not GetOrg_ID(mskBuyOrgCodeTo, "รหัสศูนย์เครื่องจักรกลผู้ซื้อ ถึง", txtBuyOrgNameTo) Then
         mLock.UnlockUI
         If mskBuyOrgCodeTo.Enabled Then
            mskBuyOrgCodeTo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf mskBuyOrgCodeFrom.Text <> gConstOrgFormat Then
      mskBuyOrgCodeTo.Text = mskBuyOrgCodeFrom.Text
      txtBuyOrgNameTo.Text = txtBuyOrgNameFrom.Text
   End If
   
   If Not modUtil.CheckOrgFromTo(mskBuyOrgCodeFrom.Text, mskBuyOrgCodeTo.Text, " รหัสศูนย์เครื่องจักรกลผู้ซื้อ ", " รหัสศูนย์เครื่องจักรกลผู้ซื้อ (ถึง) ") Then
      mLock.UnlockUI
      If mskBuyOrgCodeFrom.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, , , "วันที่จัดทำ", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(mskDate(1).Text, , , "วันที่จัดทำ (ถึง)", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateRange(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ", " วันที่จัดทำ (ถึง)") Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtOrgName.Text) = "" And Trim$(txtF104_no.Text) = "" And Trim$(txtf101_no.Text) = "" And _
      Trim$(txtF128_NO.Text) = "" And Trim$(txtOrgNameTo.Text) = "" And Trim$(txtF020.Text) = "" And _
      Trim$(txtBuyOrgNameFrom.Text) = "" And Trim$(txtBuyOrgNameTo.Text) = "" And _
      Trim$(cboPayStatus.Text) = TOTAL_STATUS And Trim$(cboStatus.Text) = TOTAL_STATUS And _
      Trim$(cboOption.Text) = OPTION_A And mskDate(0).Text = gConstMskDate) Then
         Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   
   mskOrgCode.Text = gConstOrgFormat
   cboOption.listindex = 2
   cboPayStatus.listindex = 2
   cboStatus.listindex = 3
   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI
   mskOrgCode.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_OrgAddress(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT
   
   If txt.Name = mskOrgCode.Name Then
      Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE") & gSASc.SASDGetValue(rcode, "ORG_SUBCODE")
      txtOrgName.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")
   ElseIf txt.Name = mskOrgCodeTo.Name Then
      ORG_CODE_TO = gSASc.SASDGetValue(rcode, "ORG_CODE") & gSASc.SASDGetValue(rcode, "ORG_SUBCODE")
      txtOrgNameTo.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")
   ElseIf txt.Name = mskBuyOrgCodeFrom.Name Then
      txtBuyOrgNameFrom.Text = SASDGetValue(gSASc, rcode, "ORG_NAME")
   ElseIf txt.Name = mskBuyOrgCodeTo.Name Then
      txtBuyOrgNameTo.Text = SASDGetValue(gSASc, rcode, "ORG_NAME")
   End If
   
   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Sub mskBuyOrgCodeFrom_Change()
On Error GoTo ErrHandle
   
   txtBuyOrgNameFrom.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskBuyOrgCodeFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mskBuyOrgCodeFrom.Text = gConstOrgFormat Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskBuyOrgCodeFrom, , "รหัสศูนย์เครื่องจักรกลผู้ซื้อ") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataOrg(mskBuyOrgCodeFrom, txtBuyOrgNameFrom, "รหัสศูนย์เครื่องจักรกลผู้ซื้อ") Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeTo_Change()
On Error GoTo ErrHandle
   
   txtBuyOrgNameTo.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskBuyOrgCodeTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBuyOrgCodeTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mskBuyOrgCodeTo.Text = gConstOrgFormat Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskBuyOrgCodeTo, , "ถึง") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataOrg(mskBuyOrgCodeTo, txtBuyOrgNameTo, "ถึง") Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskBuyOrgCodeTo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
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

   txtOrgName.Text = ""
   
   Call ClearGrid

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

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgCode = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode, , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode, txtOrgName, "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrgNameTo.Text = ""
   
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgCodeTo = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCodeTo, , "ถึง") Then mLock.UnlockUI: mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeTo, txtOrgNameTo, "ถึง") Then mLock.UnlockUI: mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub txtF020_Change()
On Error GoTo ErrHandle


   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF020_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtF101_No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF104_No_Change()
On Error GoTo ErrHandle


   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF104_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtF128_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ClearGrid()
On Error GoTo ErrHandle

   If MArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

