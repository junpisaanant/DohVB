VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS603 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7380
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEdit_price 
      Caption         =   "แก้ไขราคา"
      Height          =   375
      Left            =   7320
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   20
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1560
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2970
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8775
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4455
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5895
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearchF101 
      Caption         =   "ค้นหา พ. 1-01"
      Height          =   375
      Left            =   7320
      TabIndex        =   0
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
      Height          =   6675
      Left            =   0
      TabIndex        =   22
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   1
         Left            =   8430
         Style           =   1  'Graphical
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   315
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   0
         Left            =   5940
         Style           =   1  'Graphical
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   315
         Width           =   375
      End
      Begin VB.CommandButton cmdView1 
         Caption         =   "..."
         Height          =   300
         Left            =   3840
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9720
         TabIndex        =   23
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
      Begin EMS.SmartTextBox txtUpdateUser 
         Height          =   315
         Left            =   6345
         TabIndex        =   24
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3660
         TabIndex        =   25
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   645
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2200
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
      Begin EMS.SmartTextBox txtF122_no 
         Height          =   315
         Left            =   1500
         TabIndex        =   1
         Top             =   300
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtRef_101 
         Height          =   315
         Left            =   9540
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   660
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   4920
         TabIndex        =   2
         Top             =   315
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   7410
         TabIndex        =   3
         Top             =   315
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1500
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   660
         Width           =   6915
         _ExtentX        =   12197
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   250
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
      Begin MSMask.MaskEdBox mskBid_Time 
         Height          =   300
         Left            =   9540
         TabIndex        =   4
         Top             =   315
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         Enabled         =   0   'False
         MaxLength       =   5
         Mask            =   "##.##"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เสนอราคา"
         Height          =   5175
         Left            =   120
         TabIndex        =   31
         Top             =   1020
         Width           =   11475
         Begin VB.CommandButton cmdSupplier 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Left            =   2340
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   3390
            Width           =   345
         End
         Begin VB.ComboBox cboVAT 
            Height          =   315
            Left            =   1500
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   4170
            Width           =   1860
         End
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการเสนอราคา"
            Enabled         =   0   'False
            Height          =   435
            Left            =   9270
            TabIndex        =   11
            Top             =   4590
            Width           =   1995
         End
         Begin EMS.SmartTextBox txtSuppiler_address 
            Height          =   315
            Left            =   1500
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   3780
            Width           =   7515
            _ExtentX        =   13256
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
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   10
            Top             =   4125
            Width           =   1230
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   9
            Top             =   3750
            Width           =   1230
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   8
            Top             =   3390
            Width           =   1230
         End
         Begin EMS.SmartTextBox txtSuppiler_name 
            Height          =   315
            Left            =   2715
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   3390
            Width           =   6300
            _ExtentX        =   11113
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
         Begin EMS.SmartTextBox txtSuppiler_no 
            Height          =   315
            Left            =   1500
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   3390
            Width           =   825
            _ExtentX        =   1455
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin GridEX20.GridEX grdData 
            Height          =   2895
            Left            =   90
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   240
            Width           =   11235
            _ExtentX        =   19817
            _ExtentY        =   5106
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MultiSelect     =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS603.frx":0000
            FormatStyle(2)  =   "frmEMSS603.frx":015C
            FormatStyle(3)  =   "frmEMSS603.frx":020C
            FormatStyle(4)  =   "frmEMSS603.frx":02C0
            FormatStyle(5)  =   "frmEMSS603.frx":0398
            FormatStyle(6)  =   "frmEMSS603.frx":0450
            FormatStyle(7)  =   "frmEMSS603.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSS603.frx":0550
         End
         Begin EMS.SmartTextBox txtVAT 
            Height          =   315
            Left            =   3375
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   4170
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin VB.CommandButton cmdConfirmDetail 
            Caption         =   "บันทึกรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   46
            Top             =   3750
            Visible         =   0   'False
            Width           =   1230
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   47
            Top             =   4125
            Visible         =   0   'False
            Width           =   1230
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            Height          =   315
            Left            =   3780
            TabIndex        =   48
            Top             =   4200
            Width           =   135
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ภาษี"
            Height          =   315
            Left            =   900
            TabIndex        =   49
            Top             =   4200
            Width           =   495
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            Height          =   315
            Left            =   900
            TabIndex        =   38
            Top             =   3825
            Width           =   495
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสผู้เสนอราคา"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   60
            TabIndex        =   33
            Top             =   3435
            Width           =   1395
         End
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   120
         TabIndex        =   45
         Top             =   660
         Width           =   1335
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-01"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8580
         TabIndex        =   42
         Top             =   720
         Width           =   915
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประกาศสอบราคาที่"
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   120
         TabIndex        =   37
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   4260
         TabIndex        =   36
         Top             =   315
         Width           =   615
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เปิดซองวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   6480
         TabIndex        =   35
         Top             =   315
         Width           =   855
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เวลา"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9165
         TabIndex        =   34
         Top             =   315
         Width           =   315
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5550
         TabIndex        =   30
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8685
         TabIndex        =   29
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2940
         TabIndex        =   28
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   27
         Top             =   6300
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS603"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS603"
Private Const TITLE_NAME = "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
Private Const SCREEN_ID = "EMSS603"
Private mSCREEN_NO As String

Public Event UnloadForm()

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Dim mavarData() As Variant
Dim mRowCount As Long

Private lost_focus_f122_no As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mServiceName As String
Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private Const DETAIL_CONST_COL_COUNT = 38
Private Const SERVICE_CONST_COL_COUNT = 31
Private Const DETAIL_CONST_NO = 0
Private Const DETAIL_CONST_F122_ID = 1
Private Const DETAIL_CONST_SUPPLIER_ID = 2
Private Const DETAIL_CONST_SUPPLIER_CODE = 3
Private Const DETAIL_CONST_SUPPLIER_NAME = 4
Private Const DETAIL_CONST_VAT_TYPE = 5
Private Const DETAIL_CONST_PART_ID = 6
Private Const DETAIL_CONST_PART_CODE = 7
Private Const DETAIL_CONST_PART_NAME = 8
Private Const DETAIL_CONST_MAKE_ID = 9
Private Const DETAIL_CONST_MAKE_CODE = 10
Private Const DETAIL_CONST_MAKE_NAME = 11
Private Const DETAIL_CONST_UNIT_ID = 12
Private Const DETAIL_CONST_UNIT_CODE = 13
Private Const DETAIL_CONST_UNIT_SHORT_NAME = 14
Private Const DETAIL_CONST_QUANTITY = 15
Private Const DETAIL_CONST_OFFER_PRICE = 16
Private Const DETAIL_CONST_SHOW_TOTAL_OFFER_PRICE = 17
Private Const DETAIL_CONST_NEGO_PRICE = 18
Private Const DETAIL_CONST_NEGO_RPICE_1 = 19
Private Const DETAIL_CONST_NEGO_PRICE_2 = 20
Private Const DETAIL_CONST_FINAL_NEGO_PRICE = 21
Private Const DETAIL_CONST_SHOW_TOTAL_NEGO_PRICE = 22
Private Const DETAIL_CONST_VAT_TYPE_NAME = 23
Private Const DETAIL_CONST_VAT_RATE = 24
Private Const DETAIL_CONST_FLAG_QUALIFY = 25
Private Const DETAIL_CONST_F101_ID = 26
Private Const DETAIL_CONST_F122_R_ID = 27
Private Const DETAIL_CONST_CREATE_USER = 28
Private Const DETAIL_CONST_CREATE_DATETIME = 29
Private Const DETAIL_CONST_UPDATE_USER = 30
Private Const DETAIL_CONST_UPDATE_DATETIME = 31
Private Const DETAIL_CONST_SUPPLIER_ADDRESS = 32
Private Const DETAIL_CONST_VAT_AMOUNT = 33
Private Const DETAIL_CONST_TOT_OFFER_PRICE_NOVAT = 34
Private Const DETAIL_CONST_TOT_NEGO_PRICE_NOVAT = 35
Private Const DETAIL_CONST_TOTAL_OFFER_PRICE = 36
Private Const DETAIL_CONST_TOTAL_NEGO_PRICE = 37

'CONST OF SERVICE
Private Const SERVICE_CONST_NO = 0
Private Const SERVICE_CONST_F122_ID = 1
Private Const SERVICE_CONST_SUPPLIER_ID = 2
Private Const SERVICE_CONST_SUPPLIER_CODE = 3
Private Const SERVICE_CONST_SUPPLIER_NAME = 4

Private Const SERVICE_CONST_DESCRIPTION = 5
Private Const SERVICE_CONST_UNIT = 6
Private Const SERVICE_CONST_QUANTITY = 7
Private Const SERVICE_CONST_OFFER_PRICE = 8
'Private Const SERVICE_CONST_TOTAL_OFFER_PRICE = 9
Private Const SERVICE_CONST_SHOW_TOTAL_OFFER_PRICE = 9

Private Const SERVICE_CONST_NEGO_PRICE = 10
Private Const SERVICE_CONST_NEGO_PRICE_1 = 11
Private Const SERVICE_CONST_NEGO_PRICE_2 = 12
Private Const SERVICE_CONST_FINAL_NEGO_PRICE = 13
'Private Const SERVICE_CONST_TOTAL_NEGO_PRICE = 14
Private Const SERVICE_CONST_SHOW_TOTAL_NEGO_PRICE = 14

Private Const SERVICE_CONST_VAT_TYPE_NAME = 15
Private Const SERVICE_CONST_VAT_RATE = 16
Private Const SERVICE_CONST_FLAG_QUALIFY = 17

Private Const SERVICE_CONST_F101_ID = 18
Private Const SERVICE_CONST_F122_R_ID = 19

Private Const SERVICE_CONST_CREATE_USER = 20
Private Const SERVICE_CONST_CREATE_DATETIME = 21
Private Const SERVICE_CONST_UPDATE_USER = 22
Private Const SERVICE_CONST_UPDATE_DATETIME = 23

Private Const SERVICE_CONST_VAT_TYPE = 24
Private Const SERVICE_CONST_SUPPLIER_ADDRESS = 25

Private Const SERVICE_CONST_VAT_AMOUNT = 26
Private Const SERVICE_CONST_TOT_OFFER_PRICE_NOVAT = 27
Private Const SERVICE_CONST_TOT_NEGO_PRICE_NOVAT = 28
Private Const SERVICE_CONST_TOTAL_OFFER_PRICE = 29
Private Const SERVICE_CONST_TOTAL_NEGO_PRICE = 30


'ข้อมูล showdata all
Private msDoc_no As String
Private msDoc_date As String
Private msMoney_type As String

Private msSuppiler_no As String
Private msSuppiler_name As String
Private msSuppiler_add As String
Private msDoc_date1 As String
Private msDoc_date2 As String

Private Type TypeInput_Stack
   F122_ID As String
   F101_ID As String
   Org_ID As String
   Org_Code As String
   Org_Name As String
   BUDGET_TYPE As String
   Req_Type As String
   Procure_Type As String
   SUPPLIER_ID As String
   SUPPLIER_NO As String
   supplier_name As String
   SUPPLIER_ADDRESS As String
   VAT_TYPE As String
   VAT_RATE As String
   DOC_STATUS As String
   FLAG_QUALIFY As String
End Type
Private mF122_603 As TypeInput_Stack
Private OldmF122_603 As TypeInput_Stack

Private Const Check_True As String = "-1"
Private Const Check_False As String = "0"

Private pSASD As Long
Private rcode As Long
Private RowCount As Long
Private sData As String
Private sSERVICE_OPTION As String
Private pData() As String
Private pCode As String
Private pMsg As String

Dim pDETAIL_PART_ID() As String
Dim pDETAIL_UNIT_ID() As String
Dim pDETAIL_QUANTITY() As String
Dim pDETAIL_F122_ORDER_N() As String
Dim pSERVICE_DESCRIPTION() As String
Dim pSERVICE_UNIT() As String
Dim pSERVICE_QUANTITY() As String
Dim pSERVICE_DOH_NO() As String
Dim pSERVICE_SERVICE_PRIVATE_ID() As String
Dim pSERVICE_SEQ_NO() As String
Dim pSERVICE_F122_ORDER_N() As String

Private OldmskBid_Time As String
Private OldtxtCreateDate As String
Private OldtxtCreateUser As String
Private OldtxtF122_no As String
Private OldtxtRef_101 As String
Private OldtxtRemark As String
Private OldtxtSuppiler_address As String
Private OldtxtSuppiler_name As String
Private OldtxtSuppiler_no As String
Private OldtxtUpdateDate As String
Private OldtxtUpdateUser As String
Private OldmskDate0 As String
Private OldmskDate1 As String
Private OldoptInVat As Boolean
Private OldoptNotInVat As Boolean
Private OldcboVAT As Long

Dim ROW_DETAIL As Long
Dim ROW_SERVICE As Long

Dim OldStrF122_No As String
Private lost_focus_supplier As String
Private lMax_Supplier As Long
Private mOld_Doc_no As String
'20/04/2548
Private mCONST_VAT As String
Private isCHANGE_VAT As Boolean
'20/04/2548

Private mLastRow As Long

Private mBlnAddFromWarning As Boolean

Public Property Let AddFromWarning(ByVal pData As Boolean)
   mBlnAddFromWarning = pData
End Property

Public Function SetDataFromWarning(ByVal pF101Id As String, ByVal pF101No As String, ByVal pReqType As String) As Boolean
On Error GoTo ErrHandle
   SetDataFromWarning = False
   
   iModeOld = iMode
   iMode = Add
   
   Call ClearAll
   Call Clear_mF122_603
   
   Call SetMode(Me, iMode)
   Call SetButtonDetail("Pre_Add")
   
   mF122_603.F101_ID = pF101Id
   txtRef_101.Text = pF101No
   mF122_603.Req_Type = pReqType
   gCurrReq_Type = mF122_603.Req_Type
   Call PreCondition
   
   If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
      Call Get_Data_F101_D
   ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
      Call Get_Data_F101_Service
   End If
   
   Call SetButton(iMode)
   cboVAT.listindex = 0
   
   SetDataFromWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDataFromWarning")
   Err.Raise gErrhandler.LastErrNo, "SetDataFromWarning", gErrhandler.LastErrMsg
End Function

Private Sub cboVAT_Click()
On Error GoTo ErrHandle
    If Not mLock.lockUI Then
        Exit Sub
    End If
    
    If iMode = Add Or iMode = edit Then

            If cboVAT.listindex = 2 Then
                txtVAT.Text = "0"
                txtVAT.Enabled = False
            Else
                 txtVAT.Enabled = True
                 If Not Get_Vat Then
                    If mskDate(0).Text <> gConstMskDate Then
                       txtVAT.Text = "0"
                    End If
                 Else
                       
                       If Trim$(txtVAT.Text) = "" Or Trim$(txtVAT.Text) = "0" Then
                          txtVAT.Text = mF122_603.VAT_RATE
                       End If
                          
                 End If
            End If
    End If
    
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cboVAT_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

'
'Private Sub cmdDate_Click(Index As Integer)
'
'   Call ClickCalendar(mskDate)
'
'End Sub



Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sRow As String

   If Not mLock.lockUI Then
      Exit Sub
   End If

   sRow = grdData.row
   If MyDeleteClick Then
      iMode = Initial
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
      Call SetButtonDetail("Initial")
   Else
'      iMode = Ready
'      Call SetButton(iMode)
'      Call SetMode(Me, iMode)
'      Call SetButtonDetail("Ready")
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   Call ClearField
   Call ClearFieldDetail
   
'   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
'      Call initGrid
'   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
'      Call InitGrid_Service
'   End If
   Call PreCondition

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MyDeleteClick = False
   'sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      Call LoadData
      Call SelectData
      GoTo BEFORE_EXIT
   End If

   'Call LoadData
   MyDeleteClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
Dim iRow As Long
Dim i As Long
Dim lCol As Long
Dim lRow As Long
Dim numRow As Long
  
   'VALIDATE
   If Trim$(txtSuppiler_name.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label13.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSuppiler_no.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   iRow = grdData.row
   numRow = grdData.ItemCount
   
   If MsgBox("ต้องการลบข้อมูลผู้เสนอราคาหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   mCArray.Remove grdData.RowIndex(iRow)
   
   For i = 1 To numRow - 1
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         mCArray(i, DETAIL_CONST_NO) = i
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         mCArray(i, SERVICE_CONST_NO) = i
      End If
   Next i
   
   mCGridEx.Rebind
   
   If grdData.ItemCount = 0 Then
      txtSuppiler_no.Text = ""
      txtSuppiler_no.Enabled = False
      txtSuppiler_name.Text = ""
      txtSuppiler_address.Text = ""
      mF122_603.SUPPLIER_ID = ""
      cmdSupplier.Enabled = False
      cmdEditDetail.Enabled = False
      cmdDeleteDetail.Enabled = False
      cboVAT.Enabled = False
      txtVAT.Enabled = False
      
      If cmdAddDetail.Enabled And cmdAddDetail.Visible Then
         mLock.UnlockUI
         cmdAddDetail.SetFocus
      End If
      
   Else
      grdData.row = 1
      Call SelectData
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Const lDistanceBetweenFrame = 360
Dim iRow As Long

   iRow = grdData.row

'   If txtSuppiler_name.Text <> "" Then
      frmEMSS604.lSUPPLIER_ID = mF122_603.SUPPLIER_ID
      frmEMSS604.lSUPPLIER_NAME = mF122_603.supplier_name
      frmEMSS604.lSUPPLIER_NO = mF122_603.SUPPLIER_NO
      frmEMSS604.lF122_ID = mF122_603.F122_ID
      'frmEMSS604.lREQ_TYPE = mF122_603.Req_Type
      If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
         frmEMSS604.lF122_R_ID = mCArray(iRow, DETAIL_CONST_F122_R_ID)
      ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
         frmEMSS604.lF122_R_ID = mCArray(iRow, SERVICE_CONST_F122_R_ID)
      End If
      
      '20/04/2548
      If cboVAT.listindex = 0 Then
         frmEMSS604.lVAT_TYPE = "V"
      ElseIf cboVAT.listindex = 1 Then
         frmEMSS604.lVAT_TYPE = "E"
      ElseIf cboVAT.listindex = 2 Then
        frmEMSS604.lVAT_TYPE = "N"
      End If
      '20/04/2548
      
      frmEMSS604.lREQ_TYPE = mF122_603.Req_Type
      
      If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
         frmEMSS604.lVAT_RATE = mCArray(iRow, DETAIL_CONST_VAT_RATE)
      ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
         frmEMSS604.lVAT_RATE = mCArray(iRow, SERVICE_CONST_VAT_RATE)
      End If
      
      frmEMSS604.lCREATE_USER = Trim$(txtCreateUser.Text)
      frmEMSS604.lCREATE_DATETIME = Trim$(txtCreateDate.Text)
      frmEMSS604.lUPDATE_USER = Trim$(txtUpdateUser.Text)
      frmEMSS604.lUPDATE_DATETIME = Trim$(txtUpdateDate.Text)
      
      If mF122_603.SUPPLIER_ID <> "" Then
         frmEMSS604.lSERVICE_OPTION = "1"
      Else
         frmEMSS604.lSERVICE_OPTION = "2"
      End If
      
      frmEMSS604.lStyle = "VIEW"
      'Call Openform_Child(frmEMSS604, frmMain.hwnd, True)
      frmEMSS604.l603_LEFT = frmMain.Left + Frame4.Left
      frmEMSS604.l603_TOP = frmMain.Top + Frame4.Top + lDistanceBetweenFrame
      frmEMSS604.SetFrm603 = Me
      frmEMSS604.Show vbModal, Me
      
      If frmEMSS604.ChooseSave Then
         'mCArray(iRow, DETAIL_CONST_TOTAL_OFFER_PRICE) = frmEMSS604.TOTAL_COL_OFFER_PRICE
         'mCArray(iRow, DETAIL_CONST_TOTAL_NEGO_PRICE) = frmEMSS604.TOTAL_COL_NEGO_PRICE
         'mCGridEx.Rebind
         'Call InitGrid
         Call LoadData
         Call SelectData
      End If
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_price_Click()
On Error GoTo ErrHandle
Dim iRow As Long
Const lDistanceBetweenFrame = 360
Dim OldUser As String
Dim OldUpdateDatetime As String


   iRow = grdData.row
   OldUser = Trim$(txtUpdateUser.Text)
   OldUpdateDatetime = Trim$(txtUpdateDate.Text)
   

   If txtSuppiler_name.Text <> "" Then
      frmEMSS604.lSUPPLIER_ID = mF122_603.SUPPLIER_ID
      frmEMSS604.lSUPPLIER_NAME = mF122_603.supplier_name
      frmEMSS604.lSUPPLIER_NO = mF122_603.SUPPLIER_NO
      frmEMSS604.lF122_ID = mF122_603.F122_ID
      '20/04/2548
      If cboVAT.listindex = 0 Then
         frmEMSS604.lVAT_TYPE = "V"
      ElseIf cboVAT.listindex = 1 Then
         frmEMSS604.lVAT_TYPE = "E"
      ElseIf cboVAT.listindex = 2 Then
        frmEMSS604.lVAT_TYPE = "N"
      End If
      '20/04/2548
      If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
         frmEMSS604.lF122_R_ID = mCArray(iRow, DETAIL_CONST_F122_R_ID)
      ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
         frmEMSS604.lF122_R_ID = mCArray(iRow, SERVICE_CONST_F122_R_ID)
      End If
      
      frmEMSS604.lREQ_TYPE = mF122_603.Req_Type
      
      If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
         frmEMSS604.lVAT_RATE = mCArray(iRow, DETAIL_CONST_VAT_RATE)
      ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
         frmEMSS604.lVAT_RATE = mCArray(iRow, SERVICE_CONST_VAT_RATE)
      End If
      
      frmEMSS604.lCREATE_USER = Trim$(txtCreateUser.Text)
      frmEMSS604.lCREATE_DATETIME = Trim$(txtCreateDate.Text)
      frmEMSS604.lUPDATE_USER = Trim$(txtUpdateUser.Text)
      frmEMSS604.lUPDATE_DATETIME = Trim$(txtUpdateDate.Text)
      
      If mF122_603.SUPPLIER_ID <> "" Then
         frmEMSS604.lSERVICE_OPTION = "1"
      Else
         frmEMSS604.lSERVICE_OPTION = "2"
      End If
      frmEMSS604.lStyle = "EDIT"
      'Call Openform_Child(frmEMSS604, frmMain.hwnd, True)
      
      txtUpdateUser.Text = ""
      txtUpdateDate.Text = ""
      
      frmEMSS604.l603_LEFT = frmMain.Left + Frame4.Left
      frmEMSS604.l603_TOP = frmMain.Top + Frame4.Top + lDistanceBetweenFrame
      
      frmEMSS604.SetFrm603 = Me
      frmEMSS604.Show vbModal, Me
      
      If frmEMSS604.ChooseSave Then
         Call LoadData
         Call SelectData
      Else
         txtUpdateUser.Text = OldUser
         txtUpdateDate.Text = OldUpdateDatetime
      End If
      
   End If

BEFORE_EXIT:
   'Call Change_Check_Box("Edit")
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_price_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
Dim iRow As Long
Dim i As Long
Dim strTEMP As String
Dim OldVAT_TYPE_INDEX As Long
   
   If grdData.ItemCount <= 0 Then
      'MsgBox "ไม่มีข้อมูล ผู้เสนราคา", vbExclamation, MSG_TITLE_EXCLAMATION
      Call MsgBox(GetMsg(Missing_Data, Label13.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSuppiler_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtSuppiler_no.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtSuppiler_no.Enabled Then
         txtSuppiler_no.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Len(txtSuppiler_name.Text) = 0 Then
      MsgBox GetMsg(Invalid_Data, "รหัสผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtSuppiler_no.Enabled Then
         txtSuppiler_no.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   '18/06/2548
    If Trim$(txtVAT.Text) = "" Then
       Call GetResMsg(0, GetMsg(Missing_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtVAT.Enabled Then
          mLock.UnlockUI
          txtVAT.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    
    If Not IsNumeric(Trim$(txtVAT.Text)) Then
       Call GetResMsg(0, GetMsg(Invalid_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtVAT.Enabled Then
          mLock.UnlockUI
          txtVAT.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    '18/06/2548
   
   iRow = grdData.row
   
   
   If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
            
         mCArray(iRow, DETAIL_CONST_SUPPLIER_ID) = mF122_603.SUPPLIER_ID
         mCArray(iRow, DETAIL_CONST_SUPPLIER_CODE) = Trim$(txtSuppiler_no.Text)
         mCArray(iRow, DETAIL_CONST_SUPPLIER_NAME) = Trim$(txtSuppiler_name.Text)
         mCArray(iRow, DETAIL_CONST_SUPPLIER_ADDRESS) = Trim$(txtSuppiler_address.Text)
         
        '21/04/2548
        If mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "V" Then
           OldVAT_TYPE_INDEX = 0
        ElseIf mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "E" Then
           OldVAT_TYPE_INDEX = 1
        ElseIf mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "N" Then
           OldVAT_TYPE_INDEX = 2
        End If
        
        If OldVAT_TYPE_INDEX <> cboVAT.listindex Then
           Call UPDATE_VAT_IN_GRID
        End If
        
        '21/04/2548
   
   
      If cboVAT.listindex = 0 Then '0
         mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "V"
         mCArray.data(iRow, DETAIL_CONST_VAT_TYPE_NAME) = "ราคารวม VAT"
      ElseIf cboVAT.listindex = 1 Then '1
         mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "E"
         mCArray.data(iRow, DETAIL_CONST_VAT_TYPE_NAME) = "ราคาไม่รวม VAT"
      ElseIf cboVAT.listindex = 2 Then '2
         mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "N"
         mCArray.data(iRow, DETAIL_CONST_VAT_TYPE_NAME) = "ไม่อยู่ในระบบ VAT"
      End If
      
      '18/04/2548
          '20/04/2548
             strTEMP = mCArray.data(iRow, DETAIL_CONST_VAT_RATE)
             If Trim$(strTEMP) <> Trim$(txtVAT.Text) Then
                isCHANGE_VAT = True
             End If
          '20/04/2548
      mCArray.data(iRow, DETAIL_CONST_VAT_RATE) = Trim$(txtVAT.Text)
      
      '18/04/2548
      
   ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
      
         mCArray(iRow, SERVICE_CONST_SUPPLIER_ID) = mF122_603.SUPPLIER_ID
         mCArray(iRow, SERVICE_CONST_SUPPLIER_CODE) = Trim$(txtSuppiler_no.Text)
         mCArray(iRow, SERVICE_CONST_SUPPLIER_NAME) = Trim$(txtSuppiler_name.Text)
         mCArray(iRow, SERVICE_CONST_SUPPLIER_ADDRESS) = Trim$(txtSuppiler_address.Text)
        
        '21/04/2548
         If mCArray.data(iRow, SERVICE_CONST_VAT_TYPE) = "V" Then
            OldVAT_TYPE_INDEX = 0
         ElseIf mCArray.data(iRow, SERVICE_CONST_VAT_TYPE) = "E" Then
            OldVAT_TYPE_INDEX = 1
         ElseIf mCArray.data(iRow, SERVICE_CONST_VAT_TYPE) = "N" Then
            OldVAT_TYPE_INDEX = 2
         End If
         
         If OldVAT_TYPE_INDEX <> cboVAT.listindex Then
            Call UPDATE_VAT_IN_GRID
         End If
        
        '21/04/2548
   
         If cboVAT.listindex = 0 Then '0
            mCArray.data(iRow, SERVICE_CONST_VAT_TYPE) = "V"
            mCArray.data(iRow, SERVICE_CONST_VAT_TYPE_NAME) = "ราคารวม VAT"
         ElseIf cboVAT.listindex = 1 Then '1
            mCArray.data(iRow, SERVICE_CONST_VAT_TYPE) = "E"
            mCArray.data(iRow, SERVICE_CONST_VAT_TYPE_NAME) = "ราคาไม่รวม VAT"
         ElseIf cboVAT.listindex = 2 Then '2
            mCArray.data(iRow, SERVICE_CONST_VAT_TYPE) = "N"
            mCArray.data(iRow, SERVICE_CONST_VAT_TYPE_NAME) = "ไม่อยู่ในระบบ VAT"
         End If
      
      '18/04/2548
          '20/04/2548
             strTEMP = mCArray.data(iRow, SERVICE_CONST_VAT_RATE)
             If Trim$(strTEMP) <> Trim$(txtVAT.Text) Then
                isCHANGE_VAT = True
             End If
          '20/04/2548
      mCArray.data(iRow, SERVICE_CONST_VAT_RATE) = Trim$(txtVAT.Text)
      '18/04/2548
      
   End If
     
   mCGridEx.RefreshRowIndex (iRow)
   
   
   grdData.row = iRow
   
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub UPDATE_VAT_IN_GRID()
On Error GoTo ErrHandle
Dim strSHOW_OFFER As String
Dim strSHOW_NEGO As String
Dim iRow As Long

     iRow = grdData.row
     
     If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
      
       strSHOW_OFFER = mCArray.data(iRow, DETAIL_CONST_SHOW_TOTAL_OFFER_PRICE)
       strSHOW_NEGO = mCArray.data(iRow, DETAIL_CONST_SHOW_TOTAL_NEGO_PRICE)
       
       If cboVAT.listindex = 0 Then 'V
          mCArray.data(iRow, DETAIL_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(((CDbl_EX(strSHOW_OFFER) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text)))), 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(((CDbl_EX(strSHOW_NEGO) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text)))), 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOTAL_OFFER_PRICE) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOTAL_NEGO_PRICE) = Format_Number(strSHOW_NEGO, 2, True)
       ElseIf cboVAT.listindex = 1 Then 'E
          mCArray.data(iRow, DETAIL_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(strSHOW_NEGO, 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOTAL_OFFER_PRICE) = Format_Number((CDbl_EX(strSHOW_OFFER) + ((CDbl_EX(strSHOW_OFFER) * CDbl_EX(Trim$(txtVAT.Text))) / 100)), 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOTAL_NEGO_PRICE) = Format_Number((CDbl_EX(strSHOW_NEGO) + ((CDbl_EX(strSHOW_NEGO) * CDbl_EX(Trim$(txtVAT.Text))) / 100)), 2, True)
       ElseIf cboVAT.listindex = 2 Then 'N
          mCArray.data(iRow, DETAIL_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(strSHOW_NEGO, 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOTAL_OFFER_PRICE) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, DETAIL_CONST_TOTAL_NEGO_PRICE) = Format_Number(strSHOW_NEGO, 2, True)
       End If
      
      
     ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
   
       strSHOW_OFFER = mCArray.data(iRow, SERVICE_CONST_SHOW_TOTAL_OFFER_PRICE)
       strSHOW_NEGO = mCArray.data(iRow, SERVICE_CONST_SHOW_TOTAL_NEGO_PRICE)
       
       If cboVAT.listindex = 0 Then 'V
          mCArray.data(iRow, SERVICE_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(((CDbl_EX(strSHOW_OFFER) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text)))), 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(((CDbl_EX(strSHOW_NEGO) * 100) / (100 + CDbl_EX(Trim$(txtVAT.Text)))), 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOTAL_OFFER_PRICE) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOTAL_NEGO_PRICE) = Format_Number(strSHOW_NEGO, 2, True)
       ElseIf cboVAT.listindex = 1 Then 'E
          mCArray.data(iRow, SERVICE_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(strSHOW_NEGO, 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOTAL_OFFER_PRICE) = Format_Number((CDbl_EX(strSHOW_OFFER) + ((CDbl_EX(strSHOW_OFFER) * CDbl_EX(Trim$(txtVAT.Text))) / 100)), 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOTAL_NEGO_PRICE) = Format_Number((CDbl_EX(strSHOW_NEGO) + ((CDbl_EX(strSHOW_NEGO) * CDbl_EX(Trim$(txtVAT.Text))) / 100)), 2, True)
       ElseIf cboVAT.listindex = 2 Then 'N
          mCArray.data(iRow, SERVICE_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(strSHOW_NEGO, 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOTAL_OFFER_PRICE) = Format_Number(strSHOW_OFFER, 2, True)
          mCArray.data(iRow, SERVICE_CONST_TOTAL_NEGO_PRICE) = Format_Number(strSHOW_NEGO, 2, True)
       End If
          
     End If
     
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UPDATE_VAT_IN_GRID")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg

End Sub


Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
''   Me.Hide
   RaiseEvent UnloadForm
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
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Function
   End If
   
   Login = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Login")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim mclsArray As ClsReport
Dim sCoh_no As String
Dim Errcode As Long

   
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF602
   
   Set mclsArray.VSPrinter = frmPreview.mSVSP


   Call mclsArray.AddParam(txtF122_no.Text, "F122_NO")
   Call mclsArray.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
   Call mclsArray.AddParam(gUser.Org_ID, "ORG_ID")
   
'############# Preview Report ################
   If Not mclsArray.Previews(Errcode) Then GoTo BEFORE_EXIT
   
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
      
'   Call Change_Check_Box("Edit_non")
   If MySaveClick Then
      Call LoadData
      Call SelectData
      Me.Enabled = True
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
      Call SetButtonDetail("Ready")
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
Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle

   MySaveClick = False
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not ValidateBidTime Then
         Call MsgBox("รูปแบบของเวลาไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskBid_Time.SetFocus
      End If
   If Not Get_Vat Then
      GoTo BEFORE_EXIT
   End If
      
   If grdData.ItemCount = 0 Then
      Call MsgBox("กรุณาเลือกผู้เสนอราคา", vbExclamation, MSG_TITLE_EXCLAMATION)
      If txtSuppiler_no.Enabled And txtSuppiler_no.Visible Then
         mLock.UnlockUI
         txtSuppiler_no.SetFocus
      ElseIf cmdAddDetail.Enabled And cmdAddDetail.Visible Then
         mLock.UnlockUI
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case iMode
      Case Add
         If Not AddData Then
            GoTo BEFORE_EXIT
         Else
'            Call SaveOld
            If grdData.row = 1 Then
               grdData.RowSelected(0) = True
            End If
            lost_focus_f122_no = Trim$(txtF122_no.Text)
         End If
      Case edit
         If Not EditData Then
            GoTo BEFORE_EXIT
         Else
            If Not LoadData(True) Then GoTo BEFORE_EXIT
            
            If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
               Call Get_Data_F101_D
            ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
               Call Get_Data_F101_Service
            End If
            
            If Not E6_Update_F122_Price Then GoTo BEFORE_EXIT
            If grdData.row = 1 Then
               grdData.RowSelected(0) = True
            End If
         End If
   End Select
   MySaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Function E6_Update_F122_Price() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sData As String
Dim lRows As Long
Dim i As Long
Dim sF122_ID As String
Dim sF122_R_ID As String
Dim sREQ_TYPE As String
Dim sTOTAL_AMOUNT_OFFER As String
Dim sTOTAL_AMOUNT_NEGO As String
Dim sUSER_NAME As String
Dim sPART_ID As String
Dim sOFFER_PRICE As String
Dim sNEGO_PRICE As String
Dim sNEGO_PRICE_1 As String
Dim sNEGO_PRICE_2 As String
Dim sDESCRIPTION As String

'20/04/2548
Dim sTOT_AMOUNT_OFFER_NOVAT As String
Dim sTOT_AMOUNT_NEGO_NOVAT As String
Dim strTEMP As String
Dim strVAT_AMOUNT As String
'20/04/2548
   
   E6_Update_F122_Price = False
      
   'INPUT RELATION
   lRows = 0
   pSASD = gSASc.SASDAlloc
   
   For i = 1 To mCArray.ItemCount
         
      'INPUT HEADER
      
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "H") Then GoTo BEFORE_EXIT
      'F122_ID
      If Not SASDAddVar(gSASc, pSASD, "F122_ID", mF122_603.F122_ID) Then GoTo BEFORE_EXIT
      'F122_R_ID
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
               sF122_R_ID = mCArray.data(i, DETAIL_CONST_F122_R_ID)
               sTOTAL_AMOUNT_OFFER = Format_Number(mCArray.data(i, DETAIL_CONST_TOTAL_OFFER_PRICE), 2, False)
               sTOTAL_AMOUNT_NEGO = Format_Number(mCArray.data(i, DETAIL_CONST_TOTAL_NEGO_PRICE), 2, False)
               sTOT_AMOUNT_OFFER_NOVAT = Format_Number(mCArray.data(i, DETAIL_CONST_TOT_OFFER_PRICE_NOVAT), 2, False)
               sTOT_AMOUNT_NEGO_NOVAT = Format_Number(mCArray.data(i, DETAIL_CONST_TOT_NEGO_PRICE_NOVAT), 2, False)
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
               sF122_R_ID = mCArray.data(i, SERVICE_CONST_F122_R_ID)
               sTOTAL_AMOUNT_OFFER = Format_Number(mCArray.data(i, SERVICE_CONST_TOTAL_OFFER_PRICE), 2, False)
               sTOTAL_AMOUNT_NEGO = Format_Number(mCArray.data(i, SERVICE_CONST_TOTAL_NEGO_PRICE), 2, False)
               sTOT_AMOUNT_OFFER_NOVAT = Format_Number(mCArray.data(i, SERVICE_CONST_TOT_OFFER_PRICE_NOVAT), 2, False)
               sTOT_AMOUNT_NEGO_NOVAT = Format_Number(mCArray.data(i, SERVICE_CONST_TOT_NEGO_PRICE_NOVAT), 2, False)
      End If
      
      If mF122_603.VAT_TYPE = "N" Then
         strVAT_AMOUNT = "0.00"
      Else
         strVAT_AMOUNT = Format_Number((CDbl_EX(sTOTAL_AMOUNT_OFFER) - CDbl_EX(sTOT_AMOUNT_OFFER_NOVAT)), 2, False)
      End If
      If Not SASDAddVar(gSASc, pSASD, "VAT_AMOUNT", strVAT_AMOUNT) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSASc, pSASD, "F122_R_ID", sF122_R_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_OFFER", sTOTAL_AMOUNT_OFFER) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NEGO", sTOTAL_AMOUNT_NEGO) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_OFFER_NOVAT", sTOT_AMOUNT_OFFER_NOVAT) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TOT_AMOUNT_NEGO_NOVAT", sTOT_AMOUNT_NEGO_NOVAT) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", gCurrReq_Type) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
      
      'CALL SERVICE
      ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   '   If Not CallService(gSASc, "E6_UpdF122_Price", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
   '         GoTo BEFORE_EXIT
   '      End If
      If Not CallService(gSASc, "E6_UpdF122_Price", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

      If Not SASDShow_Return_Update(gSASc, lngOutCode) Then
         GoTo BEFORE_EXIT
      End If
      
      lRows = lRows + 1
   Next i
   
   If gSASc.SASDGetValue(lngOutCode, "UPDATE_USER") <> "" Then
      txtUpdateUser.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   End If
   If gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME") <> "" Then
      txtUpdateDate.Text = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
   End If

E6_Update_F122_Price = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_Update_F122_Price")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg

End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
      
   If mF122_603.F101_ID = "" Then
      Call MsgBox("กรุณาเลือกเลขที่ พ.1-01", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdSearchF101.Enabled And cmdSearchF101.Visible Then
          cmdSearchF101.SetFocus
      Else
         txtRef_101.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtF122_no.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF122_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date_MaskEd(mskDate(0), Label2.Caption, True) Then
      mLock.UnlockUI
      mskDate(0).Enabled = True
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(1).Text, True, , Label3.Caption, , False) Then
      mLock.UnlockUI
      mskDate(1).Enabled = True
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskBid_Time.Text) <> "__.__" Then
      If Not ValidateBidTime Then
         Call MsgBox("รูปแบบของเวลาไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskBid_Time.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtRef_101.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label6.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRef_101.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount = 0 Then
     
        Call MsgBox("กรุณากรอกข้อมูลผู้เสนอราคา", vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If cmdAddDetail.Enabled Then
           cmdAddDetail.SetFocus
        End If
        GoTo BEFORE_EXIT
     
    End If

    '18/06/2548
    If Trim$(txtVAT.Text) = "" Then
       Call GetResMsg(0, GetMsg(Missing_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtVAT.Enabled Then
          mLock.UnlockUI
          txtVAT.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    
    If Not IsNumeric(Trim$(txtVAT.Text)) Then
       Call GetResMsg(0, GetMsg(Invalid_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtVAT.Enabled Then
          mLock.UnlockUI
          txtVAT.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    '18/06/2548
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iModeOld = iMode
   
   frmEMSS623.Show vbModal, Me
   If frmEMSS623.Choose Then
      lost_focus_f122_no = ""
      txtF122_no.Text = frmEMSS623.gF122_NO
      mF122_603.F122_ID = frmEMSS623.gF122_ID
      mskDate(0).Text = frmEMSS623.gF122_DATE
      mF122_603.Req_Type = frmEMSS623.gREQ_TYPE
      gCurrReq_Type = mF122_603.Req_Type
      Call LoadData
      If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
         Call Get_Data_F101_D
      ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
         Call Get_Data_F101_Service
      End If
      
      Call SelectData
      iMode = Ready
   Else
      iMode = iModeOld
   End If

BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS623)
   Set frmEMSS623 = Nothing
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

Private Sub cmdSearchF101_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   ' START EDIT 24/8/2555
   frmEMSS622.gFLAG_FOR_F128 = "Y"
   ' END EDIT
   
   frmEMSS622.lDOC_STATUS = "N"
   frmEMSS622.lPROCURE_METHOD = gProcureMethod.Quotation
   frmEMSS622.lDATA_FLAG = "A"
   frmEMSS622.Show vbModal, Me
   If frmEMSS622.gConfirm Then
      Call ClearFieldDetail
      mF122_603.F101_ID = frmEMSS622.gF101_ID
      txtRef_101.Text = frmEMSS622.gF101_NO
      'mskDate(1).Text = frmEMSS622.gF101_Date
      'frmEMSS622.gTot_Amount
      mF122_603.Req_Type = frmEMSS622.gREQ_TYPE
      gCurrReq_Type = mF122_603.Req_Type
      Call PreCondition
'      Call Change_Check_Box("Edit")
      
      
      'Call LoadData
      If Trim$(txtF122_no.Text) = "" Then
         mLock.UnlockUI
         If txtF122_no.Enabled Then
            txtF122_no.SetFocus
         End If
      End If
      
      If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
         Call Get_Data_F101_D
      ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
         Call Get_Data_F101_Service
      End If
      
         'cmdSearchF101.Enabled = False
         iMode = Add
         Call SetButton(iMode)
'         If mF122_603.F122_ID = "" Then
'            Call ClearField
'         End If
         
         cboVAT.listindex = 0
      
      'iMode = Ready
   Else
      'iMode = iModeOld
      mLock.UnlockUI
      cmdSearchF101.SetFocus
   End If

BEFORE_EXIT:
   Call Unload(frmEMSS622)
   Set frmEMSS622 = Nothing
   Screen.MousePointer = vbDefault
   'Call SetButton(iMode)
   'Call SetMode(Me, iMode)
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF101_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Trim$(mskDate(1).Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label3.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   frmEMSS627.Show vbModal, Me
   If frmEMSS627.Choose Then
     
      lost_focus_supplier = ""
      mF122_603.SUPPLIER_ID = frmEMSS627.gSUPPLIER_ID
      mF122_603.SUPPLIER_NO = frmEMSS627.gSUPPLIER_CODE
      mF122_603.supplier_name = frmEMSS627.gSUPPLIER_NAME
      mF122_603.SUPPLIER_ADDRESS = frmEMSS627.gSUPPLIER_ADDRESS
      
      txtSuppiler_no.Text = mF122_603.SUPPLIER_NO
      lost_focus_supplier = Trim$(txtSuppiler_no.Text)
      txtSuppiler_name.Text = mF122_603.supplier_name
      txtSuppiler_address.Text = mF122_603.SUPPLIER_ADDRESS
         
      If Trim$(txtSuppiler_no.Text) <> "" Then
         Call Get_Supplier
      End If
         
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS627)
   Set frmEMSS627 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Get_Supplier() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sSUPPLIER_CODE As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

   Get_Supplier = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
      
   sSUPPLIER_CODE = Trim$(txtSuppiler_no.Text)
   
   If sSUPPLIER_CODE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_CODE", sSUPPLIER_CODE) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   
   
'###################################  CALL SERVICE  ####################################'
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetSupplier", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetSupplier" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, "E6_GetSupplier", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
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
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   'OUTPUT
   mF122_603.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID[0]")
   mF122_603.SUPPLIER_NO = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE[0]")
   mF122_603.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME[0]")
   txtSuppiler_name.Text = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME[0]")
   mF122_603.SUPPLIER_ADDRESS = gSASc.SASDGetValue(rcode, "ADDRESS[0]")
   txtSuppiler_address.Text = gSASc.SASDGetValue(rcode, "ADDRESS[0]")
   
   lost_focus_supplier = Trim$(txtSuppiler_no.Text)
   
   Get_Supplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Supplier")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
'''''Private Function Get_Vat() As Boolean
'''''On Error GoTo ErrHandle
'''''Dim i As Long
'''''Dim sVAT_DATE As String
'''''Dim pCode As String
'''''Dim pMsg As String
'''''Dim pMsgDetail As String
'''''
'''''   Get_Vat = False
'''''
'''''   pSASD = gSASc.SASDAlloc
'''''   If Not SASDClear(gSASc, pSASD) Then
'''''      GoTo BEFORE_EXIT
'''''   End If
'''''
'''''   If Trim$(mskDate(0).Text) = gConstMskDate Then
'''''      GoTo BEFORE_EXIT
'''''   End If
'''''
'''''   If Not Validate_Date_MaskEd(mskDate(0), Label2.Caption, True) Then
'''''      GoTo BEFORE_EXIT
'''''   End If
'''''
'''''   sVAT_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
'''''
'''''
'''''   If sVAT_DATE <> "" Then
'''''      If Not SASDAddVar(gSASc, pSASD, "VAT_DATE", sVAT_DATE) Then GoTo BEFORE_EXIT
'''''   Else
'''''      GoTo BEFORE_EXIT
'''''   End If
'''''
''''''###################################  CALL SERVICE  ####################################'
'''''   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
''''''   rcode = gSASc.CallService("E6_GetVat", pSASD, CALL_SERVICE_TIMEOUT)
''''''   If rcode <= 0 Then
''''''      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetVat" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
''''''      GoTo BEFORE_EXIT
''''''   End If
'''''
'''''   If Not CallService(gSASc, "E6_GetVat", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'''''
'''''   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
'''''   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
'''''
'''''   'Check data
'''''   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
'''''   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
'''''   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
'''''   If pCode <> 0 Then
'''''      Select Case val(pCode)
'''''         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
'''''            gDetail = pMsg
'''''            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
'''''            GoTo BEFORE_EXIT
'''''         Case RET_DUPLICATE_DATA ' 1003
'''''            gDetail = pMsg
'''''            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
'''''            GoTo BEFORE_EXIT
'''''         Case RET_DATA_NOT_FOUND ' 1004
'''''            gDetail = pMsg
'''''            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
'''''            GoTo BEFORE_EXIT
'''''         Case RET_INVALID_PRECONDITION ' 1005
'''''            gDetail = pMsg
'''''            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
'''''            GoTo BEFORE_EXIT
'''''         Case RET_INVALID_DATABASE ' 1006
'''''            gDetail = pMsg
'''''            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
'''''            GoTo BEFORE_EXIT
'''''         Case RET_OVER_MAX_LIMIT_ROW ' 1007
'''''      End Select
'''''   End If
'''''
'''''   sData = gSASc.SASDGetValue(rcode, "ROWS")
'''''   Rowcount = val(sData)
'''''
'''''   'OUTPUT
'''''   mF122_603.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
'''''
'''''   Get_Vat = True
'''''
'''''BEFORE_EXIT:
'''''   Exit Function
'''''ErrHandle:
'''''   Call gErrhandler.LogError(MODULE_NAME, "Get_Vat")
'''''   MsgBox gErrhandler.LastErrMsg
'''''   If Not gErrhandler.WriteErrorStackTrace() Then
'''''      MsgBox gErrhandler.ErrorStack
'''''   End If
'''''End Function

Private Function Get_Vat() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sVAT_DATE As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

   Get_Vat = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
''   If Trim$(mskDate(0).Text) = gConstMskDate Then
''      Call MsgBox("กรุณาเลือกวันที่ก่อน", vbExclamation, MSG_TITLE_EXCLAMATION)
''      mskDate(0).Enabled = True
''      'mskDate(0).SetFocus
''      GoTo BEFORE_EXIT
''   End If
   
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
   
        If Not Validate_Date_MaskEd(mskDate(0), Label2.Caption, True) Then
           GoTo BEFORE_EXIT
        End If
        
        sVAT_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   Else
        sVAT_DATE = ""
   End If
   
   If sVAT_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "VAT_DATE", sVAT_DATE) Then GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetVat", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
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
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   'OUTPUT
   mF122_603.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
   
   Get_Vat = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Vat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdView1_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
            
   iModeOld = iMode
            
   frmEMSS623.Show vbModal, Me
   If frmEMSS623.Choose Then
      lost_focus_f122_no = ""
      txtF122_no.Text = frmEMSS623.gF122_NO
      mF122_603.F122_ID = frmEMSS623.gF122_ID
      mskDate(0).Text = frmEMSS623.gF122_DATE
      mF122_603.Req_Type = frmEMSS623.gREQ_TYPE
      gCurrReq_Type = mF122_603.Req_Type
      Call LoadData
      Call SelectData
      iMode = Ready
   Else
      iMode = iModeOld
   End If

BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS623)
   Set frmEMSS623 = Nothing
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

Private Sub cmdView2_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
         
   iModeOld = iMode
         
   frmEMSS627.Show vbModal, Me
   If frmEMSS627.Choose Then
      mF122_603.SUPPLIER_ID = frmEMSS627.gSUPPLIER_ID
      txtSuppiler_no.Text = frmEMSS627.gSUPPLIER_CODE
      txtSuppiler_name.Text = frmEMSS627.gSUPPLIER_NAME
      mF122_603.SUPPLIER_NO = frmEMSS627.gSUPPLIER_CODE
      mF122_603.supplier_name = frmEMSS627.gSUPPLIER_NAME
      txtSuppiler_address.Text = frmEMSS627.gSUPPLIER_ADDRESS
      'Call LoadData
      iMode = Ready
   Else
      iMode = iModeOld
   End If
      
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command5_Click()
On Error GoTo ErrHandle
Dim iRow As Long
      
   If Not mLock.lockUI Then
      Exit Sub
   End If

   iRow = grdData.row
      
   If iRow <> 0 Then
      Call LoadData_ExceptRow(iRow)
   End If
      
   If grdData.ItemCount = 0 Then
      cmdDelete.Enabled = False
   End If
   
   SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command5_Click")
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
   
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = TITLE_NAME
   
   If mBlnAddFromWarning Then
      mLock.UnlockUI
      If txtF122_no.Enabled Then
         txtF122_no.SetFocus
      End If
      
      mBlnAddFromWarning = False
   End If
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

   If Not mLock.lockUI Then
      Exit Sub
   End If
      
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdView1.tag = "SEARCH"
   cmdSupplier.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdEdit_price.tag = "EDIT_PRICE"
   cmdEditDetail.tag = "EDIT"
   grdData.tag = "EDIT"
   lMax_Supplier = 20
   
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   '08/04/2548
   cboVAT.AddItem ("ราคารวม VAT") 'V
   cboVAT.AddItem ("ราคาไม่รวม VAT") 'E
   cboVAT.AddItem ("ไม่อยู่ในระบบ VAT") 'N
   '08/04/2548
   
   lost_focus_f122_no = ""

'   Set mCGridEx = New CGridEX
'   Set mCArray = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   'bFromLoad = True
   
''   Call LoadData
''   If Not grdData.ItemCount > 0 Then
''      Call ClearField
''      iMode = Initial
''   Else
''      iMode = ready
''   End If
      
   Call ClearField
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ForeverLocked
   'cmdSearch.Visible = False
   'bFromLoad = False
   mOld_Doc_no = ""
   mCONST_VAT = ""
      
   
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
Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS603 = Nothing
''   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F122_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เสนอราคา", 2, jgexAlignCenter) 'SUPPLIER_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เสนอราคา", 3, jgexAlignLeft) 'SUPPLIER_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'PART_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT_SHORT_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ(รวม)", 2, jgexAlignRight)  'TOTAL_OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_RPICE_1
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE_2
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'FINAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว(รวม)", 2, jgexAlignRight) 'TOTAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ภาษี", 2, jgexAlignLeft) 'VAT_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT", 1, jgexAlignRight)  'VAT_RATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "ร้านที่ตกลงซื้อ", 2, jgexAlignCenter) 'FLAG_QUALIFY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F101_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F122R_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'CREATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'CREATE_DATETIME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UPDATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UPDATEDATETIME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ADDRESS
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_AMOUNT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_OFFER_NOVAT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_NEGO_NOVAT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_OFFER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_NEGO

   m_TotalWidth = 16

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(DETAIL_CONST_COL_COUNT)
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
Private Sub InitGrid_Service()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F122_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เสนอราคา", 2, jgexAlignLeft) 'SUPPLIER_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เสนอราคา", 3, jgexAlignLeft) 'SUPPLIER_NAME
         
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'DESCRIPTION
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UNIT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'QUANTITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'OFFER_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ(รวม)", 3, jgexAlignRight) 'TOTAL_OFFER_PRICE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE_1
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'NEGO_PRICE_2
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'FINAL_NEGO_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว(รวม)", 3, jgexAlignRight) 'TOTAL_NEGO_PRICE
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทของ VAT", 3, jgexAlignLeft) 'VAT_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT", 1, jgexAlignRight)  'VAT_RATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "ร้านที่ตกลงซื้อ", 2, jgexAlignCenter)  'FLAG_QUALIFY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F101_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'F122_R_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'CREATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'CREATE_DATETIME
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UPDATE_USER
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'UPDATE_DATETIME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_TYPE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'SUPPLIER_ADDRESS
                                                         
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'VAT_AMOUNT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_OFFER_NOVAT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_NEGO_NOVAT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_OFFER_NOVAT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False) 'TOTAL_AMOUNT_NEGO_NOVAT
 
   m_TotalWidth = 19

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(SERVICE_CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid_Service")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
         
   iModeOld = iMode
   iMode = Add
   'Call SaveOld
   Call ClearAll
   Call Clear_mF122_603
   
   Call SetMode(Me, iMode)
   Call SetButtonDetail("Pre_Add")
'   Call Change_Check_Box("Edit")
     
   mLock.UnlockUI
   If Not cmdSearchF101.Enabled Then
      cmdSearchF101.Enabled = True
   End If
   cmdSearchF101.SetFocus
''   If Not Get_Vat Then
''      If mskDate(0).Text <> gConstMskDate Then
''         txtVAT.Text = "0"
''      End If
''   Else
''         txtVAT.Text = mF122_603.VAT_RATE
''   End If
   
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call Cancel_Detail
'   Call Change_Check_Box("Edit_non")
   If iMode = edit Then
      'Call ClearAll
      Call GetOld
      Call LoadData
      Call SelectData
      'Call GetOld_mF122_603
      iMode = iModeOld
      iModeOld = edit
   ElseIf iMode = Add Then
      Call ClearAll
      Call Cancel_Detail
      mLock.UnlockUI
      If txtF122_no.Enabled Then
         txtF122_no.SetFocus
      End If
      iMode = Initial
'   Else
'      iMode = Ready
   End If
   
   
   If grdData.ItemCount = 0 Then
      Call ClearField
      iMode = Initial
   'Else
      'iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   
   
   'cmdSearch.Visible = False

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
Dim iRow As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If

   iRow = grdData.row

   iModeOld = iMode
   iMode = edit
   
   Call SaveOld
   Call SaveOld_mF122_603
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearFieldDetail
   'Call SetButtonDetail("Edit")
'''''   Call Change_Check_Box("Edit")
   cmdEdit.Enabled = False
   

   grdData.row = iRow
   Call SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Change_Check_Box(ByVal enumEdit As String)
On Error GoTo ErrHandle

   If enumEdit = "Edit_non" Then
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         grdData.Columns(DETAIL_CONST_FLAG_QUALIFY + 1).EditType = jgexEditNone
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         grdData.Columns(SERVICE_CONST_FLAG_QUALIFY + 1).EditType = jgexEditNone
      Else
         grdData.Columns(DETAIL_CONST_FLAG_QUALIFY + 1).EditType = jgexEditNone
      End If
      mCGridEx.Prompt_Clear
      mCGridEx.Rebind
   ElseIf enumEdit = "Edit" Then
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         grdData.Columns(DETAIL_CONST_FLAG_QUALIFY + 1).EditType = jgexEditCheckBox
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         grdData.Columns(SERVICE_CONST_FLAG_QUALIFY + 1).EditType = jgexEditCheckBox
      Else
         grdData.Columns(DETAIL_CONST_FLAG_QUALIFY + 1).EditType = jgexEditCheckBox
      End If
      mCGridEx.Prompt_Clear
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         mCGridEx.Prompt_Add (DETAIL_CONST_FLAG_QUALIFY + 1)
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         mCGridEx.Prompt_Add (SERVICE_CONST_FLAG_QUALIFY + 1)
      Else
         mCGridEx.Prompt_Add (DETAIL_CONST_FLAG_QUALIFY + 1)
      End If
      mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_Check_Box")
   Err.Raise gErrhandler.LastErrNo, "Change_Check_Box", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim iRow As Long, iCol As Long
Dim i As Long, j As Long
Dim ChangeToSelect As Boolean

   iRow = grdData.row
   iCol = grdData.COL
   
   Select Case grdData.COL
      Case 26
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
            If mCArray(iRow, DETAIL_CONST_FLAG_QUALIFY) = Check_False Then
               If MsgBox("ต้องการเลือกร้านค้า " & mCArray(iRow, DETAIL_CONST_SUPPLIER_NAME) & " หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
                     grdData.value(iCol) = Check_False
                     mCArray(iRow, DETAIL_CONST_FLAG_QUALIFY) = Check_False
                     
                     mCGridEx.RefreshRowIndex (iRow)
               Else
                  grdData.value(iCol) = Check_True
                  
                  mCArray(iRow, DETAIL_CONST_FLAG_QUALIFY) = Check_True
                  mCGridEx.RefreshRowIndex (iRow)
                  
                  ChangeToSelect = True
               End If
               
            ElseIf mCArray(iRow, DETAIL_CONST_FLAG_QUALIFY) = Check_True Then
               grdData.value(iCol) = Check_False
               mCArray(iRow, DETAIL_CONST_FLAG_QUALIFY) = Check_False
               mCGridEx.RefreshRowIndex (iRow)
               
               ChangeToSelect = False
            
            End If
   
            For i = 1 To grdData.ItemCount
               If i <> iRow Then
                  If ChangeToSelect Then
                     mCArray(i, DETAIL_CONST_FLAG_QUALIFY) = Check_False
                  End If
                  mCGridEx.RefreshRowIndex (i)
               End If
            Next i
            grdData.row = iRow
         End If

       Case 18
         If gCurrReq_Type = gFlagForRepair.Private Then
            If mCArray(iRow, SERVICE_CONST_FLAG_QUALIFY) = Check_False Then
               If MsgBox("ต้องการเลือก " & mCArray(iRow, DETAIL_CONST_SUPPLIER_NAME) & " หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
                     grdData.value(18) = Check_False
                     mCArray(iRow, SERVICE_CONST_FLAG_QUALIFY) = Check_False
                     
                     mCGridEx.RefreshRowIndex (iRow)
               Else
                  grdData.value(iCol) = Check_True
                  
                  mCArray(iRow, SERVICE_CONST_FLAG_QUALIFY) = Check_True
                  mCGridEx.RefreshRowIndex (iRow)
                  
                  ChangeToSelect = True
               End If
               
            ElseIf mCArray(iRow, SERVICE_CONST_FLAG_QUALIFY) = Check_True Then
               grdData.value(iCol) = Check_False
               mCArray(iRow, SERVICE_CONST_FLAG_QUALIFY) = Check_False
               mCGridEx.RefreshRowIndex (iRow)
               ChangeToSelect = False
               
            End If
            
         End If
                  
         For i = 1 To grdData.ItemCount
            If i <> iRow Then
               If ChangeToSelect Then
                  mCArray(i, SERVICE_CONST_FLAG_QUALIFY) = Check_False
               End If
               mCGridEx.RefreshRowIndex (i)
            End If
         Next i
         
   End Select
   
BEFORE_EXIT:
   Call SelectData
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim blnFlagQualify As Boolean
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   With grdData
   
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         mF122_603.SUPPLIER_ID = mCArray.data(grdData.RowIndex(grdData.row), DETAIL_CONST_SUPPLIER_ID)
         mF122_603.SUPPLIER_NO = mCArray.data(grdData.RowIndex(grdData.row), DETAIL_CONST_SUPPLIER_CODE)
         mF122_603.supplier_name = mCArray.data(grdData.RowIndex(grdData.row), DETAIL_CONST_SUPPLIER_NAME)
         mF122_603.SUPPLIER_ADDRESS = mCArray.data(grdData.RowIndex(grdData.row), DETAIL_CONST_SUPPLIER_ADDRESS)
         mF122_603.VAT_TYPE = mCArray.data(grdData.RowIndex(grdData.row), DETAIL_CONST_VAT_TYPE)
         '18/04/2548
         mF122_603.VAT_RATE = mCArray.data(grdData.RowIndex(grdData.row), DETAIL_CONST_VAT_RATE)
         '18/04/2548
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         mF122_603.SUPPLIER_ID = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_SUPPLIER_ID)
         mF122_603.SUPPLIER_NO = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_SUPPLIER_CODE)
         mF122_603.supplier_name = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_SUPPLIER_NAME)
         mF122_603.SUPPLIER_ADDRESS = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_SUPPLIER_ADDRESS)
         mF122_603.VAT_TYPE = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_VAT_TYPE)
         '18/04/2548
         mF122_603.VAT_RATE = mCArray.data(grdData.RowIndex(grdData.row), SERVICE_CONST_VAT_RATE)
         '18/04/2548
      End If
  
  End With
      
      lost_focus_supplier = ""
      txtSuppiler_no.Text = mF122_603.SUPPLIER_NO
      txtSuppiler_name.Text = mF122_603.supplier_name
      txtSuppiler_address.Text = mF122_603.SUPPLIER_ADDRESS
      If mF122_603.VAT_TYPE = "N" Then
         cboVAT.listindex = 2
      ElseIf mF122_603.VAT_TYPE = "E" Then
         cboVAT.listindex = 1
      Else
         cboVAT.listindex = 0
      End If
      
      txtVAT.Text = mF122_603.VAT_RATE
      mCONST_VAT = mF122_603.VAT_RATE
      
      If iMode = edit Then
         If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
            For i = 1 To mCArray.ItemCount
               If mCArray(i, DETAIL_CONST_FLAG_QUALIFY) = Check_True Then
                  blnFlagQualify = True
               End If
            Next i
            
            If Not blnFlagQualify Then
               If CDbl(mCArray(grdData.row, DETAIL_CONST_SHOW_TOTAL_OFFER_PRICE)) > 0 Or CDbl(mCArray(grdData.row, DETAIL_CONST_SHOW_TOTAL_NEGO_PRICE)) > 0 Then
                  cmdAddDetail.Enabled = True
                  cmdEditDetail.Enabled = False
                  cmdDeleteDetail.Enabled = False
                  
                  txtSuppiler_no.Enabled = False
                  cmdSupplier.Enabled = False
                  cboVAT.Enabled = False
                  txtVAT.Enabled = False
               Else
                  cmdAddDetail.Enabled = True
                  cmdEditDetail.Enabled = True
                  cmdDeleteDetail.Enabled = True
                     
                  txtSuppiler_no.Enabled = True
                  cmdSupplier.Enabled = True
                  cboVAT.Enabled = True
                  txtVAT.Enabled = True
               End If
            Else
               cmdAddDetail.Enabled = False
               cmdEditDetail.Enabled = False
               cmdDeleteDetail.Enabled = False
               
               txtSuppiler_no.Enabled = False
               cmdSupplier.Enabled = False
               cboVAT.Enabled = False
               txtVAT.Enabled = False
            End If
            
         ElseIf gCurrReq_Type = gFlagForRepair.Private Then
            For i = 1 To mCArray.ItemCount
               If mCArray(i, SERVICE_CONST_FLAG_QUALIFY) = Check_True Then
                  blnFlagQualify = True
               End If
            Next i
            
            If Not blnFlagQualify Then
               If CDbl(mCArray(grdData.row, SERVICE_CONST_SHOW_TOTAL_OFFER_PRICE)) > 0 Or CDbl(mCArray(grdData.row, SERVICE_CONST_SHOW_TOTAL_NEGO_PRICE)) > 0 Then
                  cmdAddDetail.Enabled = True
                  cmdEditDetail.Enabled = False
                  cmdDeleteDetail.Enabled = False
               
                  txtSuppiler_no.Enabled = False
                  cmdSupplier.Enabled = False
                  cboVAT.Enabled = False
                  txtVAT.Enabled = False
               Else
                  cmdAddDetail.Enabled = True
                  cmdEditDetail.Enabled = True
                  cmdDeleteDetail.Enabled = True
                  
                  txtSuppiler_no.Enabled = True
                  cmdSupplier.Enabled = True
                  cboVAT.Enabled = True
                  txtVAT.Enabled = True
               End If
            Else
               cmdAddDetail.Enabled = False
               cmdEditDetail.Enabled = False
               cmdDeleteDetail.Enabled = False
               
               txtSuppiler_no.Enabled = False
               cmdSupplier.Enabled = False
               cboVAT.Enabled = False
               txtVAT.Enabled = False
            End If
         End If
      End If
      

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

'   If Not grdData.COL = 18 Or Not grdData.COL = 26 Then GoTo BEFORE_EXIT
'
'   If grdData.value(grdData.COL) = Check_False Then
'      grdData.value(grdData.COL) = Check_True
'   ElseIf grdData.value(grdData.COL) = Check_True Then
'      grdData.value(grdData.COL) = Check_False
'   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   mLastRow = LastRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SelectData
   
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

Property Get sDoc_no() As String
   sDoc_no = txtF122_no.Text
End Property

Property Get sDoc_date1() As String
   sDoc_date1 = mskDate(0).Text
End Property

Property Get sDoc_date2() As String
   sDoc_date2 = mskDate(1).Text
End Property

Property Get sDoc_time() As String
   sDoc_time = mskBid_Time.Text
End Property

Property Get sSuppiler_name() As String
   sSuppiler_name = txtSuppiler_name.Text
End Property

Property Get sRef_101() As String
   sRef_101 = txtRef_101.Text
End Property

Property Get sMoney_type() As String
'   sMoney_type = txtMoney_type.Text
End Property


Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtCreateUser.Locked = True
   txtCreateUser.Enabled = False
   txtCreateDate.Locked = True
   txtCreateDate.Enabled = False
   txtUpdateUser.Locked = True
   txtUpdateUser.Enabled = False
   txtUpdateDate.Locked = True
   txtUpdateDate.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub


Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False

            End If
         Next obj
         txtF122_no.Enabled = True
         txtF122_no.Locked = False
         cmdSearchF101.Visible = False
         cmdView1.Enabled = cBoolTag(cmdView1.tag)
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         cmdDetail.Enabled = False
         cmdEdit_price.Visible = False
         cmdEdit_price.Enabled = False
         
         grdData.Enabled = cBoolTag(grdData.tag)
         grdData.AllowEdit = False
         txtRemark.Enabled = False
         
         cmdSupplier.Enabled = False
         
         cmdDate(0).Enabled = False
         cmdDate(1).Enabled = False
         
         cboVAT.Enabled = False
         txtVAT.Enabled = False
         
         isCHANGE_VAT = False
               
      Case Add
         'Textbox
         'cmdSearchF101.Enabled = False
         txtSuppiler_address.Enabled = False
         txtSuppiler_name.Enabled = False
         
         txtF122_no.Enabled = True
         txtF122_no.Locked = False
         txtRemark.Enabled = True
         txtRemark.Locked = False
         mskBid_Time.Enabled = True
         
         cmdEdit_price.Visible = False
         cmdView1.Enabled = False
         
         cmdAddDetail.Enabled = True
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         cmdDetail.Enabled = False
         cmdEdit_price.Visible = False
         cmdEdit_price.Enabled = False
         
         txtSuppiler_no.Enabled = False
         cmdSupplier.Enabled = False
                  
         cmdDate(0).Enabled = True
         cmdDate(1).Enabled = True
         mskDate(0).Enabled = True
         mskDate(1).Enabled = True
         mskBid_Time.Enabled = True
         txtRemark.Enabled = True
         txtRef_101.Enabled = False
         
         grdData.Enabled = cBoolTag(grdData.tag)
         grdData.AllowEdit = True
         
         cboVAT.listindex = 0
         cboVAT.Enabled = False
         txtVAT.Enabled = False
         
         isCHANGE_VAT = False
         
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
         Next obj
         cmdAddDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         If mF122_603.DOC_STATUS = "Y" Then
            cmdSupplier.Enabled = False
            grdData.Enabled = False
            grdData.AllowEdit = False
            cmdEditDetail.Enabled = False
            txtSuppiler_no.Enabled = False
            cmdSupplier.Enabled = False
            cboVAT.listindex = 0
            cboVAT.Enabled = False
            txtVAT.Enabled = False
         Else
            cmdSupplier.Enabled = True
            grdData.Enabled = cBoolTag(grdData.tag)
            grdData.AllowEdit = True
            If mCArray.ItemCount > 0 Then
               cmdEditDetail.Enabled = cBoolTag(cmdEditDetail.tag)
            End If
            txtSuppiler_no.Enabled = cmdEditDetail.Enabled
            cmdSupplier.Enabled = cmdEditDetail.Enabled
            cboVAT.listindex = 0
            cboVAT.Enabled = cmdEditDetail.Enabled
            txtVAT.Enabled = cmdEditDetail.Enabled
         End If
         cmdDetail.Enabled = False
         cmdEdit_price.Visible = False
         cmdEdit_price.Enabled = False
         
         txtSuppiler_address.Enabled = False
         txtSuppiler_name.Enabled = False
         
         cmdDate(0).Enabled = True
         cmdDate(1).Enabled = True
         mskDate(0).Enabled = True
         mskDate(1).Enabled = True
         mskBid_Time.Enabled = True
         txtRemark.Enabled = True
         
         cmdView1.Enabled = False
         
         isCHANGE_VAT = False
         
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = True
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = False
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = False
            End If
         Next obj
         cmdDetail.Enabled = True
         grdData.Enabled = cBoolTag(grdData.tag)
         grdData.AllowEdit = False
         cmdEdit_price.Visible = False
         cmdEdit_price.Enabled = False
         txtRemark.Enabled = False
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         txtSuppiler_no.Enabled = False
         cmdSupplier.Enabled = False
         txtF122_no.Locked = False
         cmdSearchF101.Enabled = False
         cmdSearchF101.Visible = False
         
         mskDate(0).Enabled = False
         mskDate(1).Enabled = False
         mskBid_Time.Enabled = False
         
'         If mF122_603.DOC_STATUS = "Y" Then
'            cmdEdit_price.Visible = False
'            cmdEdit_price.Enabled = False
'            cmdSupplier.Enabled = False
'         End If
'
         cmdEdit_price.Visible = IIf(mF122_603.DOC_STATUS = "N", True, False)
         cmdEdit_price.Enabled = cmdEdit_price.Visible And cBoolTag(cmdEdit_price.tag)
         
         cmdDate(0).Enabled = False
         cmdDate(1).Enabled = False
         
         cmdView1.Enabled = True
                  
         cboVAT.Enabled = False
         txtVAT.Enabled = False
         
         isCHANGE_VAT = False
         
   End Select
         'Call Chk_Enable_Cmd
'         txtCreateUser.Locked = True
'         txtCreateDate.Locked = True
'         txtUpdateUser.Locked = True
'         txtUpdateDate.Locked = True
         
BEFORE_EXIT:
   Call ForeverLocked
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Sub SetButtonDetail(p_iActMode As String)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case "Pre_Add"
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is OptionButton Then
               obj.Enabled = True
            End If
            If TypeOf obj Is CheckBox Then
               obj.Enabled = True
            End If
         Next obj
         cmdSearchF101.Visible = True
         cmdSearchF101.Enabled = True
         txtF122_no.Enabled = False
         txtF122_no.Locked = True
         txtRemark.Enabled = False
         txtRemark.Locked = True
         mskBid_Time.Enabled = False
   
         txtSuppiler_address.Enabled = False
         txtSuppiler_name.Enabled = False
         cmdDetail.Enabled = False
         cmdEdit_price.Visible = False
         cmdView1.Enabled = False
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
         
         txtSuppiler_no.Enabled = False
         cmdSupplier.Enabled = False
         
         cmdDetail.Enabled = False
         cmdDate(0).Enabled = False
         cmdDate(1).Enabled = False
         mskDate(0).Enabled = False
         mskDate(1).Enabled = False
         mskBid_Time.Enabled = True
         txtRemark.Enabled = True
         txtRef_101.Enabled = False
         
         mskBid_Time.Enabled = False
         
         grdData.Enabled = False
         grdData.AllowEdit = False
         
         cboVAT.listindex = 0
         cboVAT.Enabled = False
         txtVAT.Enabled = False
   
      Case "Initial"
         cmdDetail.Enabled = False
         
      Case "Add"
         cmdDetail.Enabled = False
         
      Case "Edit"
         cmdDetail.Enabled = False
      
      Case "Ready"
'         grdData.Enabled = cBoolTag(grdData.Tag)
'         grdData.AllowEdit = False
          cmdSupplier.Enabled = False
          
          cmdAddDetail.Enabled = False
          cmdEditDetail.Enabled = False
          cmdDeleteDetail.Enabled = False
          cmdAddDetail.Visible = True
          cmdEditDetail.Visible = True
          cmdDeleteDetail.Visible = True
          
          cmdDetail.Enabled = True
          
          cmdConfirmDetail.Enabled = False
          cmdCancelDetail.Enabled = False
          cmdConfirmDetail.Visible = False
          cmdCancelDetail.Visible = False
         
   End Select

         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Function LoadData(Optional ByVal notRebind As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sBudget_Type As String
Dim sOrg_ID As String
Dim sCode As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim strTEMP As String
Dim strCONST_TOTAL_OFFER_PRICE As String
Dim strCONST_TOTAL_NEGO_PRICE As String
Dim strCONST_TOTAL_OFFER_NOVAT As String
Dim strCONST_TOTAL_NEGO_NOVAT As String

   LoadData = False
   
   mCArray.Clear
   If Not notRebind Then
      mCGridEx.Rebind
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sBudget_Type = gCurrBudgetEquipType
   sOrg_ID = gUser.Org_ID
   
   If Trim$(txtF122_no.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F122_NO", Trim$(txtF122_no.Text)) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sOrg_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetF122", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetF122" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   
   If Not CallService(gSASc, "E6_GetF122", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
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
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   ReDim pData(DETAIL_CONST_COL_COUNT - 1) As String

   'OUTPUT
   mF122_603.F122_ID = gSASc.SASDGetValue(rcode, "F122_ID")
   mF122_603.F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
   txtRef_101.Text = gSASc.SASDGetValue(rcode, "F101_NO")
   mF122_603.Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   mF122_603.Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE")
   
   mF122_603.Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
   mF122_603.BUDGET_TYPE = gSASc.SASDGetValue(rcode, "BUDGET_TYPE")
   txtF122_no.Text = gSASc.SASDGetValue(rcode, "F122_NO")
   mskDate(0).Text = BCDate(gSASc.SASDGetValue(rcode, "F122_DATE"))
   mskDate(1).Text = BCDate(gSASc.SASDGetValue(rcode, "BID_DATE"))

   mskBid_Time.Text = gSASc.SASDGetValue(rcode, "BID_TIME")
   mF122_603.Req_Type = gSASc.SASDGetValue(rcode, "REQ_TYPE")
   txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
   mF122_603.DOC_STATUS = gSASc.SASDGetValue(rcode, "DOC_STATUS")
   mF122_603.FLAG_QUALIFY = gSASc.SASDGetValue(rcode, "FLAG_QUALIFY")
   
   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = BCDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = BCDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   'INITGRID
   Call PreCondition
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      
      'OUTPUT RELATION
      For i = 0 To RowCount - 1
         
         'pData(DETAIL_CONST_NO) = i + 1
         pData(DETAIL_CONST_NO) = gSASc.SASDGetValue(rcode, "SUPPLIER_ORDER_N" & "[" & i & "]")
         pData(DETAIL_CONST_F122_R_ID) = gSASc.SASDGetValue(rcode, "F122_R_ID" & "[" & i & "]")
         pData(DETAIL_CONST_F122_ID) = gSASc.SASDGetValue(rcode, "F122_ID" & "[" & i & "]")
         pData(DETAIL_CONST_SUPPLIER_ID) = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
         
         pData(DETAIL_CONST_SUPPLIER_CODE) = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
         sCode = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
         
         pData(DETAIL_CONST_SUPPLIER_ADDRESS) = Get_SupplierCode(sCode)
         pData(DETAIL_CONST_SUPPLIER_NAME) = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
                  
         strTEMP = gSASc.SASDGetValue(rcode, "VAT_TYPE" & "[" & i & "]")
         If strTEMP = "N" Then
            pData(DETAIL_CONST_VAT_TYPE_NAME) = "ไม่อยู่ในระบบ VAT"
         ElseIf strTEMP = "E" Then
            pData(DETAIL_CONST_VAT_TYPE_NAME) = "ราคาไม่รวม VAT"
         Else
            pData(DETAIL_CONST_VAT_TYPE_NAME) = "ราคารวม VAT"
         End If
                  
         If gSASc.SASDGetValue(rcode, "FLAG_QUALIFY" & "[" & i & "]") = "Y" Then
            pData(DETAIL_CONST_FLAG_QUALIFY) = Check_True
         ElseIf gSASc.SASDGetValue(rcode, "FLAG_QUALIFY" & "[" & i & "]") = "N" Then
            pData(DETAIL_CONST_FLAG_QUALIFY) = Check_False
         End If
         
         
         pData(DETAIL_CONST_VAT_TYPE) = strTEMP
         pData(DETAIL_CONST_VAT_RATE) = gSASc.SASDGetValue(rcode, "VAT_RATE" & "[" & i & "]")
         'pData(DETAIL_CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
         'pData(DETAIL_CONST_OFFER_PRICE) = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
         
         '08/04/2548
         strCONST_TOTAL_OFFER_PRICE = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_OFFER" & "[" & i & "]"))
         strCONST_TOTAL_OFFER_NOVAT = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_OFFER_NOVAT" & "[" & i & "]"))
         pData(DETAIL_CONST_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_PRICE), 2, True)
         pData(DETAIL_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(Trim$(strCONST_TOTAL_OFFER_NOVAT), 2, True)
         
         '18/04/2548
         If pData(DETAIL_CONST_VAT_TYPE) = "V" Then
            'strCONST_TOTAL_OFFER_PRICE = CStr(CDbl_EX(strCONST_TOTAL_OFFER_PRICE) + (((CDbl_EX(strCONST_TOTAL_OFFER_PRICE) * CDbl_EX(txtVAT.Text)) / 100)))
            pData(DETAIL_CONST_SHOW_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_PRICE), 2, True)
         ElseIf pData(DETAIL_CONST_VAT_TYPE) = "E" Then
            pData(DETAIL_CONST_SHOW_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_NOVAT), 2, True)
         ElseIf pData(DETAIL_CONST_VAT_TYPE) = "N" Then
            pData(DETAIL_CONST_SHOW_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_NOVAT), 2, True)
         End If
         '18/04/2548
         
         'pData(DETAIL_CONST_TOTAL_OFFER_PRICE) = Format_Number(strCONST_TOTAL_OFFER_PRICE, 2, True)
         '08/04/2548
         
         'pData(DETAIL_CONST_NEGO_PRICE) = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
         'pData(DETAIL_CONST_NEGO_RPICE_1) = gSASc.SASDGetValue(rcode, "NEGO_RPICE_1" & "[" & i & "]")
         'pData(DETAIL_CONST_NEGO_PRICE_2) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
         'pData(DETAIL_CONST_FINAL_NEGO_PRICE) = "998"
                 
         '08/04/2548
         strCONST_TOTAL_NEGO_PRICE = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_NEGO" & "[" & i & "]"))
         strCONST_TOTAL_NEGO_NOVAT = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_NEGO_NOVAT" & "[" & i & "]"))
         pData(DETAIL_CONST_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_PRICE), 2, True)
         pData(DETAIL_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(Trim$(strCONST_TOTAL_NEGO_NOVAT), 2, True)
         
         '18/04/2548
         If pData(DETAIL_CONST_VAT_TYPE) = "V" Then
            'strCONST_TOTAL_NEGO_PRICE = CStr(CDbl_EX(strCONST_TOTAL_NEGO_PRICE) + (((CDbl_EX(strCONST_TOTAL_NEGO_PRICE) * CDbl_EX(txtVAT.Text)) / 100)))
            pData(DETAIL_CONST_SHOW_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_PRICE), 2, True)
         ElseIf pData(DETAIL_CONST_VAT_TYPE) = "E" Then
            pData(DETAIL_CONST_SHOW_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_NOVAT), 2, True)
         ElseIf pData(DETAIL_CONST_VAT_TYPE) = "N" Then
            pData(DETAIL_CONST_SHOW_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_NOVAT), 2, True)
         End If
         '18/04/2548
         
         'pData(DETAIL_CONST_TOTAL_NEGO_PRICE) = Format_Number(strCONST_TOTAL_NEGO_PRICE, 2, True)
         '08/04/2548
         
         
         pData(DETAIL_CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
         pData(DETAIL_CONST_CREATE_DATETIME) = gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
         pData(DETAIL_CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
         pData(DETAIL_CONST_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
         
'''         '18/04/2548
'''         pData(DETAIL_CONST_VAT_RATE) = CDbl_EX(gSASc.SASDGetValue(rcode, "VAT_AMOUNT" & "[" & i & "]"))
'''         '18/04/2548
         
         mCArray.Add pData
         
      Next i
      
      If Not notRebind Then
         mCGridEx.Rebind
      End If
      
      LoadData = True
  
'#############################  CALL E6_LstF122_SERVICE  ##############################'
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      
      For i = 0 To RowCount - 1
         
         'pData(SERVICE_CONST_NO) = i + 1
         pData(SERVICE_CONST_NO) = gSASc.SASDGetValue(rcode, "SUPPLIER_ORDER_N" & "[" & i & "]")
         pData(SERVICE_CONST_F122_R_ID) = gSASc.SASDGetValue(rcode, "F122_R_ID" & "[" & i & "]")
         pData(SERVICE_CONST_F122_ID) = gSASc.SASDGetValue(rcode, "F122_ID" & "[" & i & "]")
         pData(SERVICE_CONST_SUPPLIER_ID) = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
         
         pData(SERVICE_CONST_SUPPLIER_CODE) = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
         sCode = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
         
         pData(SERVICE_CONST_SUPPLIER_ADDRESS) = Get_SupplierCode(sCode)
         pData(SERVICE_CONST_SUPPLIER_NAME) = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
                  
         strTEMP = gSASc.SASDGetValue(rcode, "VAT_TYPE" & "[" & i & "]")
         If strTEMP = "N" Then
            pData(SERVICE_CONST_VAT_TYPE_NAME) = "ไม่อยู่ในระบบ VAT"
         ElseIf strTEMP = "E" Then
            pData(SERVICE_CONST_VAT_TYPE_NAME) = "ราคาไม่รวม VAT"
         Else
            pData(SERVICE_CONST_VAT_TYPE_NAME) = "ราคารวม VAT"
         End If
                  
         If gSASc.SASDGetValue(rcode, "FLAG_QUALIFY" & "[" & i & "]") = "Y" Then
            pData(SERVICE_CONST_FLAG_QUALIFY) = Check_True
         ElseIf gSASc.SASDGetValue(rcode, "FLAG_QUALIFY" & "[" & i & "]") = "N" Then
            pData(SERVICE_CONST_FLAG_QUALIFY) = Check_False
         End If
         
         
         pData(SERVICE_CONST_VAT_TYPE) = strTEMP
         
         pData(SERVICE_CONST_VAT_RATE) = gSASc.SASDGetValue(rcode, "VAT_RATE" & "[" & i & "]")
         'pData(SERVICE_CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
         'pData(SERVICE_CONST_OFFER_PRICE) = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
         
                  
         '08/04/2548
         strCONST_TOTAL_OFFER_PRICE = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_OFFER" & "[" & i & "]"))
         strCONST_TOTAL_OFFER_NOVAT = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_OFFER_NOVAT" & "[" & i & "]"))
         pData(SERVICE_CONST_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_PRICE), 2, True)
         pData(SERVICE_CONST_TOT_OFFER_PRICE_NOVAT) = Format_Number(Trim$(strCONST_TOTAL_OFFER_NOVAT), 2, True)
         
         '18/04/2548
         If pData(SERVICE_CONST_VAT_TYPE) = "V" Then
            'strCONST_TOTAL_OFFER_PRICE = CStr(CDbl_EX(strCONST_TOTAL_OFFER_PRICE) + (((CDbl_EX(strCONST_TOTAL_OFFER_PRICE) * CDbl_EX(txtVAT.Text)) / 100)))
            pData(SERVICE_CONST_SHOW_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_PRICE), 2, True)
         ElseIf pData(SERVICE_CONST_VAT_TYPE) = "E" Then
            pData(SERVICE_CONST_SHOW_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_NOVAT), 2, True)
         ElseIf pData(SERVICE_CONST_VAT_TYPE) = "N" Then
            pData(SERVICE_CONST_SHOW_TOTAL_OFFER_PRICE) = Format_Number(Trim$(strCONST_TOTAL_OFFER_NOVAT), 2, True)
         End If
         '18/04/2548
         
         'pData(SERVICE_CONST_TOTAL_OFFER_PRICE) = Format_Number(strCONST_TOTAL_OFFER_PRICE, 2, True)
         '08/04/2548
         
         
         'pData(SERVICE_CONST_NEGO_PRICE) = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
         'pData(SERVICE_CONST_NEGO_RPICE_1) = gSASc.SASDGetValue(rcode, "NEGO_RPICE_1" & "[" & i & "]")
         'pData(SERVICE_CONST_NEGO_PRICE_2) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
         'pData(SERVICE_CONST_FINAL_NEGO_PRICE) = "998"
         
         
         '08/04/2548
         strCONST_TOTAL_NEGO_PRICE = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_NEGO" & "[" & i & "]"))
         strCONST_TOTAL_NEGO_NOVAT = Trim$(gSASc.SASDGetValue(rcode, "TOT_AMOUNT_NEGO_NOVAT" & "[" & i & "]"))
         pData(SERVICE_CONST_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_PRICE), 2, True)
         pData(SERVICE_CONST_TOT_NEGO_PRICE_NOVAT) = Format_Number(Trim$(strCONST_TOTAL_NEGO_NOVAT), 2, True)
         
         '18/04/2548
         If pData(SERVICE_CONST_VAT_TYPE) = "V" Then
            'strCONST_TOTAL_NEGO_PRICE = CStr(CDbl_EX(strCONST_TOTAL_NEGO_PRICE) + (((CDbl_EX(strCONST_TOTAL_NEGO_PRICE) * CDbl_EX(txtVAT.Text)) / 100)))
            pData(SERVICE_CONST_SHOW_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_PRICE), 2, True)
         ElseIf pData(SERVICE_CONST_VAT_TYPE) = "E" Then
            pData(SERVICE_CONST_SHOW_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_NOVAT), 2, True)
         ElseIf pData(SERVICE_CONST_VAT_TYPE) = "N" Then
            pData(SERVICE_CONST_SHOW_TOTAL_NEGO_PRICE) = Format_Number(Trim$(strCONST_TOTAL_NEGO_NOVAT), 2, True)
         End If
         '18/04/2548
         
         'pData(SERVICE_CONST_TOTAL_NEGO_PRICE) = Format_Number(strCONST_TOTAL_NEGO_PRICE, 2, True)
         '08/04/2548
         
         pData(SERVICE_CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
         pData(SERVICE_CONST_CREATE_DATETIME) = gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
         pData(SERVICE_CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
         pData(SERVICE_CONST_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
         
'''         '18/04/2548
'''         pData(SERVICE_CONST_VAT_AMOUNT) = CDbl_EX(gSASc.SASDGetValue(rcode, "VAT_AMOUNT" & "[" & i & "]"))
'''         '18/04/2548
         
         mCArray.Add pData
         
      Next i
      
      If Not notRebind Then
         mCGridEx.Rebind
      End If
     
      LoadData = True
      
   End If
   
   
   
'################################  END CALL SERVICE  ##################################'

   If grdData.ItemCount > 4 Then
      cmdAddDetail.Enabled = False
   End If
   
   lost_focus_f122_no = Trim$(txtF122_no.Text)

BEFORE_EXIT:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function CDbl_EX(strTEMP As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTEMP) = "" Then
      CDbl_EX = "0"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTEMP)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub PreCondition()
On Error GoTo ErrHandle
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      Call InitGrid
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      Call InitGrid_Service
   Else
      Call InitGrid
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreCondition")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) And obj.Name <> "cboVAT" Then
           obj.Text = ""
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = 0
       End If
   Next obj
   
   mskDate(0).Text = "__/__/____"
   mskDate(1).Text = "__/__/____"
   mskBid_Time.Text = "__.__"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_Except(TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> TEMP_TEXT Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) And obj.Name <> "cboVAT" Then
           obj.Text = ""
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = 0
       End If
   Next obj
   mskDate(0).Text = "__/__/____"
   mskDate(1).Text = "__/__/____"
   mskBid_Time.Text = "__.__"
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearFieldDetail()
On Error GoTo ErrHandle
   
   txtSuppiler_no.Text = ""
   txtSuppiler_name.Text = ""
   txtSuppiler_address.Text = ""
   lost_focus_supplier = ""
   
   cboVAT.listindex = 0
   txtVAT.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearAll()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) And obj.Name <> "cboVAT" Then
           obj.Text = ""
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = 0
       End If
   Next obj
   
'   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
'      Call InitGrid
'   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
'      Call InitGrid_Service
'   End If
    Call PreCondition
   
   txtSuppiler_no.Text = ""
   txtSuppiler_name.Text = ""
   txtSuppiler_address.Text = ""
   
   cboVAT.listindex = 0
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   If mskBid_Time.Enabled Then
      mskBid_Time.Text = "__.__"
   Else
      mskBid_Time.Enabled = True
      mskBid_Time.Text = "__.__"
      mskBid_Time.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub ClearAll_Except(TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> TEMP_TEXT Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) And obj.Name <> "cboVAT" Then
           obj.Text = ""
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = 0
       End If
   Next obj
   
'   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
'      Call InitGrid
'   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
'      Call InitGrid_Service
'   End If
    Call PreCondition
   
   txtSuppiler_no.Text = ""
   txtSuppiler_name.Text = ""
   txtSuppiler_address.Text = ""
   
   cboVAT.listindex = 0
      
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   If mskBid_Time.Enabled Then
      mskBid_Time.Text = "__.__"
   Else
      mskBid_Time.Enabled = True
      mskBid_Time.Text = "__.__"
      mskBid_Time.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll_Except")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub mskBid_Time_LostFocus()
On Error GoTo ErrHandle
   If iMode <> edit Then
      If Not ValidateBidTime Then
         Call MsgBox("รูปแบบของเวลาไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskBid_Time.SetFocus
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBid_Time_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   '08/04/2548
''    If Index = 0 Then
''      If InStr(mskDate(0).Text, "_") <= 0 Then
''
''            If Not Validate_Date_MaskEd_No_Return_Error(mskDate(0), Label2.Caption, True) Then
''               GoTo BEFORE_EXIT
''            End If
''
''            If Not Get_Vat Then
''               If mskDate(0).Text <> gConstMskDate Then
''                  txtVAT.Text = "0"
''               End If
''            Else
''                  txtVAT.Text = mF122_603.VAT_RATE
''            End If
''
''      End If
''    End If
   '08/04/2548
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function Validate_Date_MaskEd_No_Return_Error(ByVal MskEd As MaskEdBox, ByVal pCaption As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim lYear As Long, lMonth As Long, lDay As Long
Dim pData As String

Validate_Date_MaskEd_No_Return_Error = False

If Not isRequire Then
   If Trim$(MskEd.Text) = "__/__/____" Then Validate_Date_MaskEd_No_Return_Error = True: GoTo BEFORE_EXIT
Else
   If Trim$(MskEd.Text) = "__/__/____" Then
      'Call GetResMsg(0, GetMsg(Missing_Data, pCaption & " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       GoTo BEFORE_EXIT
   End If
End If

pData = Trim$(MskEd.Text)
If InStr(pData, "_") <> 0 Then
   'Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

lYear = val(Right$(pData, 4))
lMonth = val(Mid(pData, 4, 2))
lDay = val(Left$(pData, 2))

If val(lDay) > 31 Or val(lMonth) > 12 Or val(lYear) < val(gConstYearLimit) Then
   'Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ. ไม่น้อยกว่า 2400]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

pData = Format$(lDay, "00") & "/" & Format$(lMonth, "00") & "/" & Format$(lYear - 543, "0000")

If Not Validate_Date(pData) Then
   'Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

Validate_Date_MaskEd_No_Return_Error = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date_MaskEd_No_Return_Error")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date_MaskEd", gErrhandler.LastErrMsg
End Function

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

Private Sub mskBid_Time_GotFocus()
On Error GoTo ErrHandle
   If mskBid_Time.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskBid_Time)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBid_Time_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF122_no_Change()
On Error GoTo ErrHandle
'Dim Old_text As String

'   If iMode = Ready And iModeOld = edit Then
'      Call ClearAll
'      Call Clear_mF122_603
'      iMode = Initial
'      Call SetMode(Me, iMode)
'      Call SetButton(iMode)
'   End If
    
    If ((iMode = Ready Or iMode = Initial) And lost_focus_f122_no <> "") Then
         'Old_text = Trim$(txtF122_no.Text)
         lost_focus_f122_no = ""
         mOld_Doc_no = ""
         'Call ClearAll
         Call ClearAll_Except("txtF122_no")
         Call Clear_mF122_603
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         'txtF122_no.Text = Old_text
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF122_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub optInVat_Click(Index As Integer)
'On Error GoTo ErrHandle
'Dim iRow As Long
'
'   iRow = grdData.Row
'   mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "V"
'   mCGridEx.Rebind
'   grdData.Row = iRow
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "optInVat_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub optNotInVat_Click(Index As Integer)
'On Error GoTo ErrHandle
'Dim iRow As Long
'
'   iRow = grdData.Row
'   mCArray.data(iRow, DETAIL_CONST_VAT_TYPE) = "N"
'   mCGridEx.Rebind
'   grdData.Row = iRow
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "optNotInVat_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'------------------------------------------------------------------------------------------------
'                                           Textbox_Event
'------------------------------------------------------------------------------------------------
Private Sub txtF122_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim obj As control
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If KeyAscii = 13 And iMode <> edit And iMode <> Add Then
      
      If Not CheckKeyPress_Permission(cmdView1.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtF122_no.Text) = "" Then
            iMode = Initial
            Call ClearField
            mLock.UnlockUI
            If txtF122_no.Enabled And txtF122_no.Visible Then
               txtF122_no.SetFocus
            End If
            Call SetMode(Me, iMode)
            Call SetButton(iMode)
            GoTo BEFORE_EXIT
      Else
            If Trim$(mOld_Doc_no) <> Trim$(txtF122_no.Text) Then
                If Not GetData() Then
                   iMode = Initial
                   Call ClearField_Except("txtF122_no")
                   mLock.UnlockUI
                   If txtF122_no.Enabled And txtF122_no.Visible Then
                      txtF122_no.SetFocus
                   End If
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   mOld_Doc_no = ""
                   GoTo BEFORE_EXIT
                Else
                   lost_focus_f122_no = Trim$(txtF122_no.Text)
                   mOld_Doc_no = Trim$(txtF122_no.Text)
                   Call LoadData
                   
                   If mF122_603.Req_Type = gFlagForRepair.Repair Or mF122_603.Req_Type = gFlagForRepair.Stock Then
                     Call Get_Data_F101_D
                  ElseIf mF122_603.Req_Type = gFlagForRepair.Private Then
                     Call Get_Data_F101_Service
                  End If
                  
                   Call SelectData
                   iMode = Ready
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                End If
            End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF122_no_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtF122_no_Change()
'On Error GoTo ErrHandle
'
' If iMode <> edit And iMode <> Add Then
'   If sMakeCodeOld <> "" Then
'      If Trim$(sMakeCodeOld) <> Trim$(txtF122_no.Text) Then
'         Call ClearField_ExceptMake
'         sMakeCodeOld = ""
'      End If
'   End If
'   If iMode = Ready Then
'      iMode = Initial
'      Call SetMode(Me, iMode)
'      Call SetButton(iMode)
'   End If
' End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtF122_no_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtF122_no_GotFocus()
On Error GoTo ErrHandle
   If txtF122_no.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtF122_no)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF122_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sF122_NO As String
Dim sBudget_Type As String
Dim sOrg_ID As String

   GetData = False
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sF122_NO = Trim$(txtF122_no.Text)
   sBudget_Type = "F"
   sOrg_ID = gUser.Org_ID
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "F122_NO", sF122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'Call Service
'   If Not CallService(gSASc, "E6_GetF122", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT) Then
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetF122", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   mF122_603.F122_ID = gSASc.SASDGetValue(lngOutCode, "F122_ID")
   mF122_603.F101_ID = gSASc.SASDGetValue(lngOutCode, "F101_ID")
   txtRef_101.Text = gSASc.SASDGetValue(lngOutCode, "F101_NO")
   mF122_603.Org_ID = gSASc.SASDGetValue(lngOutCode, "ORG_ID")
   mF122_603.Org_Code = gSASc.SASDGetValue(lngOutCode, "ORG_CODE")
   mF122_603.Org_Name = gSASc.SASDGetValue(lngOutCode, "ORG_NAME")
   mF122_603.BUDGET_TYPE = gSASc.SASDGetValue(lngOutCode, "BUDGET_TYPE")
   txtF122_no.Text = gSASc.SASDGetValue(lngOutCode, "F122_NO")
   mskDate(0).Text = BCDate(gSASc.SASDGetValue(lngOutCode, "F122_DATE"))
   mskDate(1).Text = BCDate(gSASc.SASDGetValue(lngOutCode, "BID_DATE"))
   mskBid_Time.Text = gSASc.SASDGetValue(lngOutCode, "BID_TIME")
   mF122_603.Req_Type = gSASc.SASDGetValue(lngOutCode, "REQ_TYPE")
   gCurrReq_Type = mF122_603.Req_Type
   txtRemark.Text = gSASc.SASDGetValue(lngOutCode, "REMARK")
   'เหลือ DOC_STATUS
   'เหลือ FLAG_QUALIFY
   txtCreateUser.Text = gSASc.SASDGetValue(lngOutCode, "CREATE_USER")
   txtCreateDate.Text = BCDate(gSASc.SASDGetValue(lngOutCode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(lngOutCode, "UPDATE_USER")
   txtUpdateDate.Text = BCDate(gSASc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
   
   GetData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sF122_ID As String
Dim sF101_ID As String
Dim sOrg_ID As String
Dim sBudget_Type As String
Dim sUSER_NAME As String
Dim i As Long
   DeleteData = False
   
'   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
'      sF122_ID = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), DETAIL_CONST_F122_ID))
'   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
'      sF122_ID = Trim$(mCArray.data(grdData.RowIndex(grdData.Row), SERVICE_CONST_F122_ID))
'   End If

   sF122_ID = mF122_603.F122_ID
   If Trim$(sF122_ID) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF122_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sF101_ID = mF122_603.F101_ID
   If Trim$(sF101_ID) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label6.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRef_101.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sOrg_ID = gUser.Org_ID
   sBudget_Type = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_ID", sF122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_DelF122", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E6_DelF122" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E6_DelF122", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long

Dim sF101_ID As String
Dim sF122_NO As String
Dim sF122_DATE As String
Dim sBID_DATE As String
Dim sBID_TIME As String
Dim sREQ_TYPE As String
Dim sREMARK As String
Dim sOrg_ID As String
Dim sBudget_Type As String
Dim sUSER_NAME As String
Dim sF122_ID As String
Dim sSUPPLIER_ID As String
Dim sVAT_TYPE As String
Dim sVAT_RATE As String
Dim sPART_ID As String
Dim sUNIT_ID As String
Dim sQUANTITY As String
Dim sDOH_NO As String
Dim sSERVICE_PRIVATE_ID As String
Dim sSEQ_NO As String
Dim sDESCRIPTION As String
Dim sUNIT As String
Dim sF122_ORDER_N As String
Dim sSUPPLIER_ORDER_N As String
Dim lRows As Long

   AddData = False

   sF101_ID = mF122_603.F101_ID
   sF122_NO = Trim$(txtF122_no.Text)
   sF122_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   sBID_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
   sBID_TIME = Trim$(mskBid_Time.Text)
   sREQ_TYPE = mF122_603.Req_Type
   sREMARK = Trim$(txtRemark.Text)
   sOrg_ID = gUser.Org_ID
   sBudget_Type = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_NO", sF122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_DATE", sF122_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BID_DATE", sBID_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BID_TIME", sBID_TIME) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "REQ_TYPE", sREQ_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT

   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then 'R, 'S
      'INPUT RELATION
      lRows = 0
      
      For i = 1 To mCArray.ItemCount
         sSUPPLIER_ORDER_N = Trim$(mCArray.data(i, DETAIL_CONST_NO))
         If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ORDER_N", sSUPPLIER_ORDER_N, lRows) Then GoTo BEFORE_EXIT
         sF122_ID = Trim$(mCArray.data(i, DETAIL_CONST_F122_ID))
         If Not SASDAddVar_Array(gSASc, pSASD, "F122_ID", sF122_ID, lRows) Then GoTo BEFORE_EXIT
         sSUPPLIER_ID = Trim$(mCArray.data(i, DETAIL_CONST_SUPPLIER_ID))
         If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID, lRows) Then GoTo BEFORE_EXIT
         
'         If optInVat(0).Value = True Then
'            sVAT_TYPE = "V"
'         Else
'            sVAT_TYPE = "N"
'         End If
'         If Not SASDAddVar_Array(gSASc, pSASD, "VAT_TYPE", sVAT_TYPE, lRows) Then GoTo BEFORE_EXIT
         
         If Not SASDAddVar_Array(gSASc, pSASD, "VAT_TYPE", Trim$(mCArray.data(i, DETAIL_CONST_VAT_TYPE)), lRows) Then GoTo BEFORE_EXIT
         If Trim$(mCArray.data(i, DETAIL_CONST_VAT_TYPE)) = "N" Then
            sVAT_RATE = "0"
         Else
            sVAT_RATE = Trim$(mCArray.data(i, DETAIL_CONST_VAT_RATE))
            'sVAT_RATE = Trim$(txtVAT.Text)
         End If
         
         'If Not SASDAddVar_Array(gSASc, pSASD, "VAT_RATE", sVAT_RATE, lRows) Then GoTo BEFORE_EXIT
         '20/04/2548
         If Not SASDAddVar_Array(gSASc, pSASD, "VAT_RATE", sVAT_RATE, lRows) Then GoTo BEFORE_EXIT
         '20/04/2548
         
'         lRows = lRows + 1
'      Next i
'      If Not SASDAddVar(gSASc, pSASD, "ROWS", lRows) Then GoTo BEFORE_EXIT
'   ElseIf gCurrReq_Type = gFlagForRepair.Stock Then 'S
'      'INPUT DETAIL
'      lRows = 0
'      For i = 1 To mCArray.ItemCount

        For j = 1 To ROW_DETAIL
            sF122_ORDER_N = pDETAIL_F122_ORDER_N(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "F122_ORDER_N", sF122_ORDER_N, j - 1) Then GoTo BEFORE_EXIT
            sPART_ID = pDETAIL_PART_ID(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, j - 1) Then GoTo BEFORE_EXIT
            sUNIT_ID = pDETAIL_UNIT_ID(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, j - 1) Then GoTo BEFORE_EXIT
            sQUANTITY = pDETAIL_QUANTITY(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, j - 1) Then GoTo BEFORE_EXIT
        Next j
        
        lRows = lRows + 1
        
      Next i
      
      If Not SASDAddVar(gSASc, pSASD, "ROWS_DETAIL", ROW_DETAIL) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ROWS_RELATION", lRows) Then GoTo BEFORE_EXIT
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then 'P
      'INPUT DETAIL SERVICE
      lRows = 0
      For i = 1 To mCArray.ItemCount
         sSUPPLIER_ORDER_N = Trim$(mCArray.data(i, SERVICE_CONST_NO))
         If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ORDER_N", sSUPPLIER_ORDER_N, lRows) Then GoTo BEFORE_EXIT
         sF122_ID = Trim$(mCArray.data(i, SERVICE_CONST_F122_ID))
         If Not SASDAddVar_Array(gSASc, pSASD, "F122_ID", sF122_ID, lRows) Then GoTo BEFORE_EXIT
         
         sSUPPLIER_ID = Trim$(mCArray.data(i, SERVICE_CONST_SUPPLIER_ID))
         If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID, lRows) Then GoTo BEFORE_EXIT
         
'         If optInVat(0).Value = True Then
'            sVAT_TYPE = "V"
'         Else
'            sVAT_TYPE = "N"
'         End If
'         If Not SASDAddVar_Array(gSASc, pSASD, "VAT_TYPE", sVAT_TYPE, lRows) Then GoTo BEFORE_EXIT
          If Not SASDAddVar_Array(gSASc, pSASD, "VAT_TYPE", Trim$(mCArray.data(i, SERVICE_CONST_VAT_TYPE)), lRows) Then GoTo BEFORE_EXIT
          If Trim$(mCArray.data(i, SERVICE_CONST_VAT_TYPE)) = "N" Then
             sVAT_RATE = "0"
          Else
             sVAT_RATE = Trim$(mCArray.data(i, SERVICE_CONST_VAT_RATE))
             'sVAT_RATE = Trim$(txtVAT.Text)
          End If
         
          If Not SASDAddVar_Array(gSASc, pSASD, "VAT_RATE", sVAT_RATE, lRows) Then GoTo BEFORE_EXIT

         For j = 1 To ROW_SERVICE
            sF122_ORDER_N = pSERVICE_F122_ORDER_N(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "F122_ORDER_N", sF122_ORDER_N, j - 1) Then GoTo BEFORE_EXIT
            sDESCRIPTION = pSERVICE_DESCRIPTION(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, j - 1) Then GoTo BEFORE_EXIT
            sUNIT = pSERVICE_UNIT(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "UNIT", sUNIT, j - 1) Then GoTo BEFORE_EXIT
            sQUANTITY = pSERVICE_QUANTITY(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, j - 1) Then GoTo BEFORE_EXIT
            sDOH_NO = pSERVICE_DOH_NO(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", sDOH_NO, j - 1) Then GoTo BEFORE_EXIT
            sSERVICE_PRIVATE_ID = pSERVICE_SERVICE_PRIVATE_ID(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_ID", sSERVICE_PRIVATE_ID, j - 1) Then GoTo BEFORE_EXIT
            sSEQ_NO = pSERVICE_SEQ_NO(j)
            If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", sSEQ_NO, j - 1) Then GoTo BEFORE_EXIT
         Next j
        
         lRows = lRows + 1
        
      Next i
      
      If Not SASDAddVar(gSASc, pSASD, "ROWS_SERVICE", ROW_SERVICE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "ROWS_RELATION", lRows) Then GoTo BEFORE_EXIT
   
   End If 'End of else

   'CALL SERVICE E6_InsF122
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_InsF122", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E6_InsF122" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_InsF122", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   mCArray.Clear

   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim lRows As Long
Dim sF122_ID As String
Dim sF101_ID As String
Dim sBudget_Type As String
Dim sF122_NO As String
Dim sF122_DATE As String
Dim sBID_DATE As String
Dim sBID_TIME As String
Dim sREMARK As String
Dim sOrg_ID As String
Dim sUSER_NAME As String
Dim sF122_R_ID As String
Dim sFLAG_QUALIFY As String
Dim sVAT_TYPE As String
Dim sVAT_RATE As String
Dim blnChkFlagQualify As Boolean
Dim pMsgThai As String
Dim sSUPPLIER_ORDER_N As String
Dim sSUPPLIER_ID As String

Dim sPART_ID As String
Dim sUNIT_ID As String
Dim sQUANTITY As String
Dim sDOH_NO As String
Dim sSERVICE_PRIVATE_ID As String
Dim sSEQ_NO As String
Dim sDESCRIPTION As String
Dim sUNIT As String
Dim sF122_ORDER_N As String

   
   EditData = False
   blnChkFlagQualify = False
   
   sF122_ID = mF122_603.F122_ID
   sF101_ID = mF122_603.F101_ID
   sBudget_Type = gCurrBudgetEquipType
   sF122_NO = Trim$(txtF122_no.Text)
   sF122_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   sBID_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
   sBID_TIME = Trim$(mskBid_Time.Text)
   sREMARK = Trim$(txtRemark.Text)
   sOrg_ID = gUser.Org_ID
   sUSER_NAME = gUser.UserName

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_ID", sF122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F101_ID", sF101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_NO", sF122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F122_DATE", sF122_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BID_DATE", sBID_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BID_TIME", sBID_TIME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
 
   'INPUT RELATION
   lRows = 0
   For i = 1 To grdData.ItemCount
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
            sSUPPLIER_ID = mCArray(i, DETAIL_CONST_SUPPLIER_ID)
            If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID, lRows) Then GoTo BEFORE_EXIT
            sSUPPLIER_ORDER_N = mCArray(i, DETAIL_CONST_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ORDER_N", sSUPPLIER_ORDER_N, lRows) Then GoTo BEFORE_EXIT
            sF122_R_ID = mCArray.data(i, DETAIL_CONST_F122_R_ID)
            If sF122_R_ID = "" Then
             sF122_R_ID = mCArray.data(i, DETAIL_CONST_F122_R_ID)
            End If
            If Not SASDAddVar_Array(gSASc, pSASD, "F122_R_ID", sF122_R_ID, lRows) Then GoTo BEFORE_EXIT
                  
            'FLAG_QUALIFY
            If mCArray.data(i, DETAIL_CONST_FLAG_QUALIFY) = Check_True Then
               sFLAG_QUALIFY = "Y"
               blnChkFlagQualify = True
            ElseIf mCArray.data(i, DETAIL_CONST_FLAG_QUALIFY) = Check_False Then
               sFLAG_QUALIFY = "N"
            Else
               sFLAG_QUALIFY = "N"
            End If
            If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_QUALIFY", sFLAG_QUALIFY, lRows) Then GoTo BEFORE_EXIT
                        
            '18/04/2548
            If Not SASDAddVar_Array(gSASc, pSASD, "VAT_TYPE", Trim$(mCArray.data(i, DETAIL_CONST_VAT_TYPE)), lRows) Then GoTo BEFORE_EXIT
            If Trim$(mCArray.data(i, DETAIL_CONST_VAT_TYPE)) = "N" Then
               sVAT_RATE = "0"
            Else
               sVAT_RATE = Trim$(mCArray.data(i, DETAIL_CONST_VAT_RATE))
               'sVAT_RATE = Trim$(txtVAT.Text)
            End If
            '18/04/2548
            If Not SASDAddVar_Array(gSASc, pSASD, "VAT_RATE", sVAT_RATE, lRows) Then GoTo BEFORE_EXIT
            
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
            sSUPPLIER_ID = mCArray(i, SERVICE_CONST_SUPPLIER_ID)
            If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ID", sSUPPLIER_ID, lRows) Then GoTo BEFORE_EXIT
            sSUPPLIER_ORDER_N = mCArray.data(i, SERVICE_CONST_NO)
            If Not SASDAddVar_Array(gSASc, pSASD, "SUPPLIER_ORDER_N", sSUPPLIER_ORDER_N, lRows) Then GoTo BEFORE_EXIT
            sF122_R_ID = mCArray.data(i, SERVICE_CONST_F122_R_ID)
            If sF122_R_ID = "" Then
             sF122_R_ID = mCArray.data(i, SERVICE_CONST_F122_R_ID)
            End If
            If Not SASDAddVar_Array(gSASc, pSASD, "F122_R_ID", sF122_R_ID, lRows) Then GoTo BEFORE_EXIT
                  
            'FLAG_QUALIFY
            If mCArray.data(i, SERVICE_CONST_FLAG_QUALIFY) = Check_True Then
               sFLAG_QUALIFY = "Y"
               blnChkFlagQualify = True
            ElseIf mCArray.data(i, SERVICE_CONST_FLAG_QUALIFY) = Check_False Then
               sFLAG_QUALIFY = "N"
            Else
               sFLAG_QUALIFY = "N"
            End If
            If Not SASDAddVar_Array(gSASc, pSASD, "FLAG_QUALIFY", sFLAG_QUALIFY, lRows) Then GoTo BEFORE_EXIT
            
            '18/04/2548
            If Not SASDAddVar_Array(gSASc, pSASD, "VAT_TYPE", Trim$(mCArray.data(i, SERVICE_CONST_VAT_TYPE)), lRows) Then GoTo BEFORE_EXIT
            If Trim$(mCArray.data(i, SERVICE_CONST_VAT_TYPE)) = "N" Then
               sVAT_RATE = "0"
            Else
               sVAT_RATE = Trim$(mCArray.data(i, SERVICE_CONST_VAT_RATE))
               'sVAT_RATE = Trim$(txtVAT.Text)
            End If
            '18/04/2548
            If Not SASDAddVar_Array(gSASc, pSASD, "VAT_RATE", sVAT_RATE, lRows) Then GoTo BEFORE_EXIT
            
      End If
      
      lRows = lRows + 1
   Next i
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", lRows) Then GoTo BEFORE_EXIT
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      For j = 1 To ROW_DETAIL
          sF122_ORDER_N = pDETAIL_F122_ORDER_N(j)
          If Not SASDAddVar_Array(gSASc, pSASD, "F122_ORDER_N", sF122_ORDER_N, j - 1) Then GoTo BEFORE_EXIT
          sPART_ID = pDETAIL_PART_ID(j)
          If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", sPART_ID, j - 1) Then GoTo BEFORE_EXIT
          sUNIT_ID = pDETAIL_UNIT_ID(j)
          If Not SASDAddVar_Array(gSASc, pSASD, "UNIT_ID", sUNIT_ID, j - 1) Then GoTo BEFORE_EXIT
          sQUANTITY = pDETAIL_QUANTITY(j)
          If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, j - 1) Then GoTo BEFORE_EXIT
      Next j
      
      If Not SASDAddVar(gSASc, pSASD, "ROWS_DETAIL", ROW_DETAIL) Then GoTo BEFORE_EXIT
      
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      For j = 1 To ROW_SERVICE
         sF122_ORDER_N = pSERVICE_F122_ORDER_N(j)
         If Not SASDAddVar_Array(gSASc, pSASD, "F122_ORDER_N", sF122_ORDER_N, j - 1) Then GoTo BEFORE_EXIT
         sDESCRIPTION = pSERVICE_DESCRIPTION(j)
         If Not SASDAddVar_Array(gSASc, pSASD, "DESCRIPTION", sDESCRIPTION, j - 1) Then GoTo BEFORE_EXIT
         sUNIT = pSERVICE_UNIT(j)
         If Not SASDAddVar_Array(gSASc, pSASD, "UNIT", sUNIT, j - 1) Then GoTo BEFORE_EXIT
         sQUANTITY = pSERVICE_QUANTITY(j)
         If Not SASDAddVar_Array(gSASc, pSASD, "QUANTITY", sQUANTITY, j - 1) Then GoTo BEFORE_EXIT
         sDOH_NO = pSERVICE_DOH_NO(j)
         If Not SASDAddVar_Array(gSASc, pSASD, "DOH_NO", sDOH_NO, j - 1) Then GoTo BEFORE_EXIT
         sSERVICE_PRIVATE_ID = pSERVICE_SERVICE_PRIVATE_ID(j)
         If Not SASDAddVar_Array(gSASc, pSASD, "SERVICE_PRIVATE_ID", sSERVICE_PRIVATE_ID, j - 1) Then GoTo BEFORE_EXIT
         sSEQ_NO = pSERVICE_SEQ_NO(j)
         If Not SASDAddVar_Array(gSASc, pSASD, "SEQ_NO", sSEQ_NO, j - 1) Then GoTo BEFORE_EXIT
      Next j
      
      If Not SASDAddVar(gSASc, pSASD, "ROWS_SERVICE", ROW_SERVICE) Then GoTo BEFORE_EXIT
      
   End If

   If blnChkFlagQualify Then
      If Not SASDAddVar(gSASc, pSASD, "CHK_QUALIFY", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "CHK_QUALIFY", "N") Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E6_UpdF122", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

          
   'If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
'   mCArray.Clear
   
   EditData = True
   
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strCode As String

   MyChooseClick = False
     
   
'   txtSuppiler_no = mCArray.data(grdData.RowIndex(grdData.Row), CONST_SUPPLIER_CODE)
'   txtSuppiler_name = mCArray.data(grdData.RowIndex(grdData.Row), CONST_SUPPLIER_NAME)
'   txtSuppiler_address = mCArray.data(grdData.RowIndex(grdData.Row), CONST_ORG_TASK)
   
   MyChooseClick = True
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub LoadData_ExceptRow(nExceptRow As Long)
On Error GoTo ErrHandle
Dim i As Long
Dim lRow As Long
      
   nExceptRow = nExceptRow - 1
   lRow = 0
   
   Call PreCondition
   
   If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
      ReDim pData(DETAIL_CONST_COL_COUNT - 1) As String
      For i = 0 To RowCount - 1
         If i <> nExceptRow Then
            'pData(DETAIL_CONST_NO) = lRow + 1
            pData(DETAIL_CONST_NO) = gSASc.SASDGetValue(rcode, "SUPPLIER_ORDER_N" & "[" & i & "]")
            pData(DETAIL_CONST_F122_ID) = gSASc.SASDGetValue(rcode, "F122_ID" & "[" & i & "]")
            pData(DETAIL_CONST_SUPPLIER_ID) = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
            pData(DETAIL_CONST_SUPPLIER_CODE) = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
            pData(DETAIL_CONST_SUPPLIER_NAME) = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
            pData(DETAIL_CONST_VAT_TYPE) = gSASc.SASDGetValue(rcode, "VAT_TYPE" & "[" & i & "]")
            pData(DETAIL_CONST_VAT_RATE) = gSASc.SASDGetValue(rcode, "VAT_RATE" & "[" & i & "]")
            pData(DETAIL_CONST_PART_ID) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]")
            pData(DETAIL_CONST_PART_CODE) = gSASc.SASDGetValue(rcode, "PART_CODE" & "[" & i & "]")
            pData(DETAIL_CONST_PART_NAME) = gSASc.SASDGetValue(rcode, "PART_NAME" & "[" & i & "]")
            pData(DETAIL_CONST_MAKE_ID) = gSASc.SASDGetValue(rcode, "MAKE_ID" & "[" & i & "]")
            pData(DETAIL_CONST_MAKE_CODE) = gSASc.SASDGetValue(rcode, "MAKE_CODE" & "[" & i & "]")
            pData(DETAIL_CONST_MAKE_NAME) = gSASc.SASDGetValue(rcode, "MAKE_NAME" & "[" & i & "]")
            pData(DETAIL_CONST_UNIT_ID) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]")
            pData(DETAIL_CONST_UNIT_CODE) = gSASc.SASDGetValue(rcode, "UNIT_CODE" & "[" & i & "]")
            pData(DETAIL_CONST_UNIT_SHORT_NAME) = gSASc.SASDGetValue(rcode, "UNIT_SHORT_NAME" & "[" & i & "]")
            pData(DETAIL_CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
            pData(DETAIL_CONST_OFFER_PRICE) = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
            pData(DETAIL_CONST_TOTAL_OFFER_PRICE) = "997"
            pData(DETAIL_CONST_NEGO_PRICE) = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
            pData(DETAIL_CONST_NEGO_RPICE_1) = gSASc.SASDGetValue(rcode, "NEGO_RPICE_1" & "[" & i & "]")
            pData(DETAIL_CONST_NEGO_PRICE_2) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
            pData(DETAIL_CONST_FINAL_NEGO_PRICE) = "998"
            pData(DETAIL_CONST_TOTAL_NEGO_PRICE) = "999"
            pData(DETAIL_CONST_FLAG_QUALIFY) = "Y"
            mCArray.Add pData
            lRow = lRow + 1
         End If
      Next i
   ElseIf gCurrReq_Type = gFlagForRepair.Private Then
      ReDim pData(SERVICE_CONST_COL_COUNT - 1) As String
      For i = 0 To RowCount - 1
        If i <> nExceptRow Then
            'pData(SERVICE_CONST_NO) = lRow + 1
            pData(SERVICE_CONST_NO) = gSASc.SASDGetValue(rcode, "SUPPLIER_ORDER_N" & "[" & i & "]")
            pData(SERVICE_CONST_F122_ID) = gSASc.SASDGetValue(rcode, "F122_ID" & "[" & i & "]")
            pData(SERVICE_CONST_SUPPLIER_ID) = gSASc.SASDGetValue(rcode, "SUPPLIER_ID" & "[" & i & "]")
            pData(SERVICE_CONST_SUPPLIER_CODE) = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE" & "[" & i & "]")
            pData(SERVICE_CONST_SUPPLIER_NAME) = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME" & "[" & i & "]")
            pData(SERVICE_CONST_DESCRIPTION) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]")
            pData(SERVICE_CONST_UNIT) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]")
            pData(SERVICE_CONST_QUANTITY) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
            pData(SERVICE_CONST_OFFER_PRICE) = gSASc.SASDGetValue(rcode, "OFFER_PRICE" & "[" & i & "]")
            pData(SERVICE_CONST_TOTAL_OFFER_PRICE) = "997"
            pData(SERVICE_CONST_NEGO_PRICE) = gSASc.SASDGetValue(rcode, "NEGO_PRICE" & "[" & i & "]")
            pData(SERVICE_CONST_NEGO_PRICE_1) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_1" & "[" & i & "]")
            pData(SERVICE_CONST_NEGO_PRICE_2) = gSASc.SASDGetValue(rcode, "NEGO_PRICE_2" & "[" & i & "]")
            pData(SERVICE_CONST_FINAL_NEGO_PRICE) = "998"
            pData(SERVICE_CONST_TOTAL_NEGO_PRICE) = "999"
            pData(DETAIL_CONST_FLAG_QUALIFY) = "Y"
            mCArray.Add pData
            lRow = lRow + 1
         End If
      Next i
   End If
      
   mCGridEx.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_ExceptRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function Get_SupplierCode(sCode As String) As String
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long

   Get_SupplierCode = ""
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If sCode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "SUPPLIER_CODE", sCode) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetSupplier", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetSupplier" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_GetSupplier", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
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
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   'OUTPUT

   Get_SupplierCode = gSASc.SASDGetValue(rcode, "ADDRESS[0]")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_SupplierCode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Get_Data_F101_D() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long

   Get_Data_F101_D = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If mF122_603.F101_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F101_ID", mF122_603.F101_ID) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_LstF101_D", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_LstF101_D" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstF101_D", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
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
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   'OUTPUT
   
   ReDim pDETAIL_F122_ORDER_N(RowCount) As String
   ReDim pDETAIL_PART_ID(RowCount) As String
   ReDim pDETAIL_UNIT_ID(RowCount) As String
   ReDim pDETAIL_QUANTITY(RowCount) As String
   
   
      ROW_DETAIL = 0
      For i = 0 To RowCount - 1
         pDETAIL_F122_ORDER_N(i + 1) = gSASc.SASDGetValue(rcode, "F101_ORDER_N" & "[" & i & "]")
         pDETAIL_PART_ID(i + 1) = gSASc.SASDGetValue(rcode, "PART_ID" & "[" & i & "]")
         pDETAIL_UNIT_ID(i + 1) = gSASc.SASDGetValue(rcode, "UNIT_ID" & "[" & i & "]")
         pDETAIL_QUANTITY(i + 1) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
         ROW_DETAIL = ROW_DETAIL + 1
      Next i
      
   Get_Data_F101_D = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Data_F101_D")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function Get_Data_F101_Service() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long

   Get_Data_F101_Service = False
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If mF122_603.F101_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F101_ID", mF122_603.F101_ID) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
     
      
'###################################  CALL SERVICE  ####################################'
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_LstF101_Service", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_LstF101_Service" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstF101_Service", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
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
   
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   'OUTPUT
   
   ReDim pSERVICE_F122_ORDER_N(RowCount) As String
   ReDim pSERVICE_DESCRIPTION(RowCount) As String
   ReDim pSERVICE_UNIT(RowCount) As String
   ReDim pSERVICE_QUANTITY(RowCount) As String
   ReDim pSERVICE_DOH_NO(RowCount) As String
   ReDim pSERVICE_SERVICE_PRIVATE_ID(RowCount) As String
   ReDim pSERVICE_SEQ_NO(RowCount) As String
   
      ROW_SERVICE = 0
      For i = 0 To RowCount - 1
         pSERVICE_F122_ORDER_N(i + 1) = gSASc.SASDGetValue(rcode, "F101_ORDER_N" & "[" & i & "]")
         pSERVICE_DESCRIPTION(i + 1) = gSASc.SASDGetValue(rcode, "DESCRIPTION" & "[" & i & "]")
         pSERVICE_UNIT(i + 1) = gSASc.SASDGetValue(rcode, "UNIT" & "[" & i & "]")
         pSERVICE_QUANTITY(i + 1) = gSASc.SASDGetValue(rcode, "QUANTITY" & "[" & i & "]")
         pSERVICE_DOH_NO(i + 1) = gSASc.SASDGetValue(rcode, "DOH_NO" & "[" & i & "]")
         pSERVICE_SERVICE_PRIVATE_ID(i + 1) = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_ID" & "[" & i & "]")
         pSERVICE_SEQ_NO(i + 1) = gSASc.SASDGetValue(rcode, "SEQ_NO" & "[" & i & "]")
         ROW_SERVICE = ROW_SERVICE + 1
      Next i
      
   Get_Data_F101_Service = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Data_F101_Service")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Clear_mF122_603()
On Error GoTo ErrHandle

   mF122_603.F122_ID = ""
   mF122_603.F101_ID = ""
   mF122_603.Org_ID = ""
   mF122_603.Org_Code = ""
   mF122_603.Org_Name = ""
   mF122_603.BUDGET_TYPE = ""
   mF122_603.Req_Type = ""
   mF122_603.SUPPLIER_ID = ""
   mF122_603.SUPPLIER_NO = ""
   mF122_603.supplier_name = ""
   mF122_603.SUPPLIER_ADDRESS = ""
   mF122_603.VAT_TYPE = ""
   mF122_603.VAT_RATE = ""
   mF122_603.DOC_STATUS = ""
   mF122_603.FLAG_QUALIFY = ""

   mCONST_VAT = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_mF122_603")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld_mF122_603()
On Error GoTo ErrHandle

   OldmF122_603.F122_ID = mF122_603.F122_ID
   OldmF122_603.F101_ID = mF122_603.F101_ID
   OldmF122_603.Org_ID = mF122_603.Org_ID
   OldmF122_603.Org_Code = mF122_603.Org_Code
   OldmF122_603.Org_Name = mF122_603.Org_Name
   OldmF122_603.BUDGET_TYPE = mF122_603.BUDGET_TYPE
   OldmF122_603.Req_Type = mF122_603.Req_Type
   OldmF122_603.SUPPLIER_ID = mF122_603.SUPPLIER_ID
   OldmF122_603.SUPPLIER_NO = mF122_603.SUPPLIER_NO
   OldmF122_603.supplier_name = mF122_603.supplier_name
   OldmF122_603.SUPPLIER_ADDRESS = mF122_603.SUPPLIER_ADDRESS
   OldmF122_603.VAT_TYPE = mF122_603.VAT_TYPE
   OldmF122_603.VAT_RATE = mF122_603.VAT_RATE
   OldmF122_603.DOC_STATUS = mF122_603.DOC_STATUS
   OldmF122_603.FLAG_QUALIFY = mF122_603.FLAG_QUALIFY

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld_mF122_603")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld_mF122_603()
On Error GoTo ErrHandle

   mF122_603.F122_ID = OldmF122_603.F122_ID
   mF122_603.F101_ID = OldmF122_603.F101_ID
   mF122_603.Org_ID = OldmF122_603.Org_ID
   mF122_603.Org_Code = OldmF122_603.Org_Code
   mF122_603.Org_Name = OldmF122_603.Org_Name
   mF122_603.BUDGET_TYPE = OldmF122_603.BUDGET_TYPE
   mF122_603.Req_Type = OldmF122_603.Req_Type
   mF122_603.SUPPLIER_ID = OldmF122_603.SUPPLIER_ID
   mF122_603.SUPPLIER_NO = OldmF122_603.SUPPLIER_NO
   mF122_603.supplier_name = OldmF122_603.supplier_name
   mF122_603.SUPPLIER_ADDRESS = OldmF122_603.SUPPLIER_ADDRESS
   mF122_603.VAT_TYPE = OldmF122_603.VAT_TYPE
   mF122_603.VAT_RATE = OldmF122_603.VAT_RATE
   mF122_603.DOC_STATUS = OldmF122_603.DOC_STATUS
   mF122_603.FLAG_QUALIFY = OldmF122_603.FLAG_QUALIFY

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld_mF122_603")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle

   OldmskBid_Time = mskBid_Time.Text
   OldtxtCreateDate = txtCreateDate.Text
   OldtxtCreateUser = txtCreateUser.Text
   OldtxtF122_no = txtF122_no.Text
   OldtxtRef_101 = txtRef_101.Text
   OldtxtRemark = txtRemark.Text
   OldtxtSuppiler_address = txtSuppiler_address.Text
   OldtxtSuppiler_name = txtSuppiler_name.Text
   OldtxtSuppiler_no = txtSuppiler_no.Text
   OldtxtUpdateDate = txtUpdateDate.Text
   OldtxtUpdateUser = txtUpdateUser.Text
   OldmskDate0 = mskDate(0).Text
   OldmskDate1 = mskDate(1).Text
      
   OldcboVAT = cboVAT.listindex

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld()
On Error GoTo ErrHandle

   If OldmskBid_Time = "" Then
      OldmskBid_Time = "__.__"
   End If
   
   mskBid_Time.Text = OldmskBid_Time
   txtCreateDate.Text = OldtxtCreateDate
   txtCreateUser.Text = OldtxtCreateUser
   txtF122_no.Text = OldtxtF122_no
   txtRef_101.Text = OldtxtRef_101
   txtRemark.Text = OldtxtRemark
   txtSuppiler_address.Text = OldtxtSuppiler_address
   txtSuppiler_name.Text = OldtxtSuppiler_name
   txtSuppiler_no.Text = OldtxtSuppiler_no
   txtUpdateDate.Text = OldtxtUpdateDate
   txtUpdateUser.Text = OldtxtUpdateUser
   If OldmskDate0 = "" Then
      OldmskDate0 = "__/__/____"
   End If
   mskDate(0).Text = OldmskDate0
   If OldmskDate1 = "" Then
      OldmskDate1 = "__/__/____"
   End If
   mskDate(1).Text = OldmskDate1
   
   cboVAT.listindex = OldcboVAT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearOld()
On Error GoTo ErrHandle

   OldmskBid_Time = "__.__"
   OldtxtCreateDate = ""
   OldtxtCreateUser = ""
   OldtxtF122_no = ""
   OldtxtRef_101 = ""
   OldtxtRemark = ""
   OldtxtSuppiler_address = ""
   OldtxtSuppiler_name = ""
   OldtxtSuppiler_no = ""
   OldtxtUpdateDate = ""
   OldtxtUpdateUser = ""
   OldmskDate0 = "__/__/____"
   OldmskDate1 = "__/__/____"
   OldoptInVat = True
   OldoptNotInVat = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If txtRemark.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtRemark)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSuppiler_no_Change()
On Error GoTo ErrHandle
   
   If lost_focus_supplier <> "" Then
      lost_focus_supplier = ""
      mF122_603.SUPPLIER_ID = ""
      txtSuppiler_address.Text = ""
      txtSuppiler_no.Text = ""
      txtSuppiler_name.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSuppiler_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSuppiler_no_GotFocus()
On Error GoTo ErrHandle
   If txtSuppiler_no.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtSuppiler_no)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSuppiler_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSuppiler_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   If KeyAscii <> 13 And (iMode = Add Or iMode = edit) Then
      txtSuppiler_address.Text = ""
      txtSuppiler_name.Text = ""
      mF122_603.SUPPLIER_ID = ""
      
      cboVAT.listindex = 0
      
   ElseIf KeyAscii = 13 Then
      If Trim$(txtSuppiler_no.Text) <> "" Then
         If Not Get_Supplier Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSuppiler_no_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateBidTime() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sHOUR As String
Dim sMINUTE As String
Dim strTEMP As String
   
   ValidateBidTime = False

   If mskBid_Time.Text = "__.__" Then
      ValidateBidTime = True
      GoTo BEFORE_EXIT
   End If

   If iMode = Add Or iMode = edit Then
         
         sHOUR = ""
         sMINUTE = ""
         strTEMP = Trim$(mskBid_Time.Text)
         
         '##.##
         i = InStr(strTEMP, ".")
         sHOUR = Left$(strTEMP, i - 1)
         sMINUTE = Mid$(strTEMP, i + 1)
           
         If sHOUR = "24" Then
            If CLng(sMINUTE) >= 0 And CLng(sMINUTE) <= 59 Then
               sHOUR = "00"
               If mskBid_Time.Enabled Then
                  mskBid_Time.Text = sHOUR & "." & sMINUTE
               Else
                  mskBid_Time.Enabled = True
                  mskBid_Time.Text = sHOUR & "." & sMINUTE
                  mskBid_Time.Enabled = False
               End If
            End If
         End If
         
         If sHOUR = "00" And sMINUTE = "00" Then
            sHOUR = "24"
            If mskBid_Time.Enabled Then
               mskBid_Time.Text = sHOUR & "." & sMINUTE
            Else
               mskBid_Time.Enabled = True
               mskBid_Time.Text = sHOUR & "." & sMINUTE
               mskBid_Time.Enabled = False
            End If
         End If
         
         If Not IsNumeric(sHOUR) Then
            GoTo BEFORE_EXIT
         Else
            If CLng(sHOUR) > 24 Then
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Not IsNumeric(sMINUTE) Then
            GoTo BEFORE_EXIT
         Else
            If CLng(sMINUTE) > 59 Then
               GoTo BEFORE_EXIT
            End If
         End If
         
      End If
   
   ValidateBidTime = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBidTime")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearFieldDetail

   cmdAddDetail.Enabled = False
   cmdEditDetail.Visible = False
   cmdDeleteDetail.Visible = False
   grdData.Enabled = False
   cmdConfirmDetail.Visible = True
   cmdConfirmDetail.Enabled = True
   cmdCancelDetail.Visible = True
   cmdCancelDetail.Enabled = True
'   cmdSave.enabled = False
'   cmdCancel.enabled = False
   txtSuppiler_no.Enabled = True
   txtSuppiler_no.Locked = False
   cmdSupplier.Enabled = True
   
   cboVAT.listindex = 0
   cboVAT.Enabled = True
   txtVAT.Enabled = True
   Call Get_Vat
   
   If Trim$(txtVAT.Text) = "" Or Trim$(txtVAT.Text) = "0" Then
      txtVAT.Text = mF122_603.VAT_RATE
   End If
   
   If txtSuppiler_no.Visible And txtSuppiler_no.Enabled Then
      mLock.UnlockUI
      txtSuppiler_no.SetFocus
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

Private Sub ClearSubField()
On Error GoTo ErrHandle

   txtSuppiler_no.Text = ""
   txtSuppiler_name.Text = ""
   txtSuppiler_address.Text = ""
   cboVAT.listindex = 0
   lost_focus_supplier = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubField")
   Err.Raise gErrhandler.LastErrNo, "ClearSubField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call Cancel_Detail
'   cmdCancel.enabled = True
'   cmdSave.enabled = True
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

Private Sub Cancel_Detail()
On Error GoTo ErrHandle

   Call ClearFieldDetail

   cmdAddDetail.Enabled = True
   cmdEditDetail.Visible = True
   cmdDeleteDetail.Visible = True

   cmdConfirmDetail.Visible = False
   cmdCancelDetail.Visible = False
   
   cboVAT.Enabled = False
   txtVAT.Enabled = False
   
   If grdData.ItemCount > 0 Then
      cmdSupplier.Enabled = True
      cmdEditDetail.Enabled = True
      cmdDeleteDetail.Enabled = True
      
      
      txtSuppiler_name.Enabled = False
      txtSuppiler_address.Enabled = False
      txtSuppiler_no.Enabled = True
      txtSuppiler_no.Locked = False
      cmdSupplier.Enabled = True
      cboVAT.Enabled = True
      txtVAT.Enabled = True
      
      cboVAT.listindex = 0

      grdData.row = grdData.ItemCount
      Call SelectData
      
      
   Else

      txtSuppiler_no.Enabled = False
      txtSuppiler_name.Enabled = False
      txtSuppiler_address.Enabled = False
      cmdSupplier.Enabled = False
      cboVAT.listindex = 0
      txtVAT.Text = ""
      cboVAT.Enabled = False
      txtVAT.Enabled = False

'      If txtSuppiler_no.Visible And txtSuppiler_no.Enabled Then
'         mLock.UnlockUI
'         txtSuppiler_no.SetFocus
'      End If

   End If
   
   grdData.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cancel_Detail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirmDetail_Click()
On Error GoTo ErrHandle
Dim iRow As Long
Dim iNo As Long
Dim i As Long
Dim pDataChild() As String
   
   If Not mLock.lockUI Then
      Exit Sub
   End If

   'VALIDATE
   If txtSuppiler_no.Text = "" Or txtSuppiler_name.Text = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label13.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSuppiler_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '18/06/2548
    If Trim$(txtVAT.Text) = "" Then
       Call GetResMsg(0, GetMsg(Missing_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtVAT.Enabled Then
          mLock.UnlockUI
          txtVAT.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    
    If Not IsNumeric(Trim$(txtVAT.Text)) Then
       Call GetResMsg(0, GetMsg(Invalid_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       If txtVAT.Enabled Then
          mLock.UnlockUI
          txtVAT.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    '18/06/2548
   
   'VALIDATE VAT_RATE
   If cboVAT.listindex = 0 Or cboVAT.listindex = 1 Then
        If txtVAT.Text = "" Then
           Call MsgBox(GetMsg(Missing_Data, "VAT RATE"), vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI
           txtVAT.SetFocus
           GoTo BEFORE_EXIT
        End If
   End If
   
   If cboVAT.listindex = 0 Then
      mF122_603.VAT_TYPE = "V"
   ElseIf cboVAT.listindex = 1 Then
      mF122_603.VAT_TYPE = "E"
   ElseIf cboVAT.listindex = 2 Then
      mF122_603.VAT_TYPE = "N"
   End If

   If grdData.ItemCount < lMax_Supplier And Trim$(txtSuppiler_name.Text) <> "" Then
         
      If gCurrReq_Type = gFlagForRepair.Repair Or gCurrReq_Type = gFlagForRepair.Stock Then
         ReDim pDataChild(DETAIL_CONST_COL_COUNT - 1) As String
         iRow = grdData.ItemCount
         
         If iRow > 0 Then
            For i = 1 To iRow
               If mCArray(i, DETAIL_CONST_SUPPLIER_ID) = mF122_603.SUPPLIER_ID Then
                  Call MsgBox(GetMsg(Duplicate_Data, "ผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            Next i
         End If
         
         If mCArray(iRow, DETAIL_CONST_NO) = "" Then
            iNo = 0
         Else
            iNo = CLng(mCArray(iRow, DETAIL_CONST_NO))
         End If
         pDataChild(DETAIL_CONST_NO) = CStr(iNo + 1)
         pDataChild(DETAIL_CONST_F122_ID) = mF122_603.F122_ID
         pDataChild(DETAIL_CONST_SUPPLIER_ID) = mF122_603.SUPPLIER_ID
         pDataChild(DETAIL_CONST_SUPPLIER_CODE) = Trim$(txtSuppiler_no.Text)
         pDataChild(DETAIL_CONST_SUPPLIER_NAME) = Trim$(txtSuppiler_name.Text)
         pDataChild(DETAIL_CONST_SUPPLIER_ADDRESS) = Trim$(txtSuppiler_address.Text)
         pDataChild(DETAIL_CONST_VAT_TYPE) = mF122_603.VAT_TYPE
         pDataChild(DETAIL_CONST_VAT_RATE) = mF122_603.VAT_RATE
         pDataChild(DETAIL_CONST_TOTAL_OFFER_PRICE) = "0.00"
         pDataChild(DETAIL_CONST_TOTAL_NEGO_PRICE) = "0.00"
         pDataChild(DETAIL_CONST_SHOW_TOTAL_OFFER_PRICE) = "0.00"
         pDataChild(DETAIL_CONST_SHOW_TOTAL_NEGO_PRICE) = "0.00"
         'pDataChild(CONST_FLAG_QUALIFY) = gSASc.SASDGetValue(rcode, "FLAG_QUALIFY" & "[" & i & "]")
         pDataChild(DETAIL_CONST_FLAG_QUALIFY) = "0"
         
         '18/04/2548
         If mF122_603.VAT_TYPE = "V" Then
            pDataChild(DETAIL_CONST_VAT_TYPE_NAME) = "ราคารวม VAT"
         ElseIf mF122_603.VAT_TYPE = "E" Then
            pDataChild(DETAIL_CONST_VAT_TYPE_NAME) = "ราคาไม่รวม VAT"
         ElseIf mF122_603.VAT_TYPE = "N" Then
            pDataChild(DETAIL_CONST_VAT_TYPE_NAME) = "ไม่อยู่ในระบบ VAT"
         End If
         
         pDataChild(DETAIL_CONST_VAT_RATE) = Trim$(txtVAT.Text)
         '18/04/2548
         
         mCArray.Add pDataChild
         mCGridEx.Rebind
         grdData.row = iRow + 1
      ElseIf gCurrReq_Type = gFlagForRepair.Private Then
         ReDim pDataChild(SERVICE_CONST_COL_COUNT - 1) As String
         iRow = grdData.ItemCount
         
         If iRow > 0 Then
            For i = 1 To iRow
               If mCArray(i, SERVICE_CONST_SUPPLIER_ID) = mF122_603.SUPPLIER_ID Then
                  Call MsgBox(GetMsg(Duplicate_Data, "ผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            Next i
         End If
         
         If mCArray(iRow, SERVICE_CONST_NO) = "" Then
            iNo = 0
         Else
            iNo = CLng(mCArray(iRow, SERVICE_CONST_NO))
         End If
         pDataChild(SERVICE_CONST_NO) = CStr(iNo + 1)
         pDataChild(SERVICE_CONST_F122_ID) = mF122_603.F122_ID
         pDataChild(SERVICE_CONST_SUPPLIER_ID) = mF122_603.SUPPLIER_ID
         pDataChild(SERVICE_CONST_SUPPLIER_CODE) = Trim$(txtSuppiler_no.Text)
         pDataChild(SERVICE_CONST_SUPPLIER_NAME) = Trim$(txtSuppiler_name.Text)
         pDataChild(SERVICE_CONST_SUPPLIER_ADDRESS) = Trim$(txtSuppiler_address.Text)
         pDataChild(SERVICE_CONST_TOTAL_OFFER_PRICE) = "0.00"
         pDataChild(SERVICE_CONST_TOTAL_NEGO_PRICE) = "0.00"
         pDataChild(SERVICE_CONST_SHOW_TOTAL_OFFER_PRICE) = "0.00"
         pDataChild(SERVICE_CONST_SHOW_TOTAL_NEGO_PRICE) = "0.00"
         'pDataChild(CONST_FLAG_QUALIFY) = gSASc.SASDGetValue(rcode, "FLAG_QUALIFY" & "[" & i & "]")
         pDataChild(SERVICE_CONST_FLAG_QUALIFY) = "0"
         pDataChild(SERVICE_CONST_VAT_TYPE) = mF122_603.VAT_TYPE
         
         '18/04/2548
         If mF122_603.VAT_TYPE = "V" Then
            pDataChild(SERVICE_CONST_VAT_TYPE_NAME) = "ราคารวม VAT"
         ElseIf mF122_603.VAT_TYPE = "E" Then
            pDataChild(SERVICE_CONST_VAT_TYPE_NAME) = "ราคาไม่รวม VAT"
         ElseIf mF122_603.VAT_TYPE = "N" Then
            pDataChild(SERVICE_CONST_VAT_TYPE_NAME) = "ไม่อยู่ในระบบ VAT"
         End If
         
         pDataChild(SERVICE_CONST_VAT_RATE) = Trim$(txtVAT.Text)
         '18/04/2548
         
         mCArray.Add pDataChild
         mCGridEx.Rebind
         grdData.row = iRow + 1
      End If
      
   Else
      MsgBox "จำนวนผู้เสนอราคาครบแล้ว", vbOKOnly + vbInformation, MSG_TITLE_INFORMATION
   End If
   
   Call ClearFieldDetail
'   If txtSuppiler_no.Enabled And txtSuppiler_no.Visible Then
'      mLock.UnlockUI
'      txtSuppiler_no.SetFocus
'   End If
   
   cboVAT.Enabled = True
   txtVAT.Enabled = True
   Call Get_Vat
   cboVAT.listindex = 0
   
   If Trim$(txtVAT.Text) = "" Or Trim$(txtVAT.Text) = "0" Then
      txtVAT.Text = mF122_603.VAT_RATE
   End If
   
   If txtSuppiler_no.Visible And txtSuppiler_no.Enabled Then
      mLock.UnlockUI
      cmdAddDetail.Enabled = False
      txtSuppiler_no.SetFocus
   End If
   
   'grdData.Row = grdData.ItemCount
   'Call SelectData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirmDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVAT_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   If KeyAscii = 13 Then
   
        If Trim$(txtVAT.Text) <> "" And IsNumeric(txtVAT.Text) Then
           Call ChangeVat
        End If
        
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_KeyPress")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDataInGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtVAT_LostFocus()
On Error GoTo ErrHandle

   If Trim$(txtVAT.Text) <> "" And IsNumeric(txtVAT.Text) Then
      Call ChangeVat
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtVAT_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDataInGrid", gErrhandler.LastErrMsg
End Sub


Private Sub ChangeVat()
On Error GoTo ErrHandle


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeVat")
   Err.Raise gErrhandler.LastErrNo, "Validate_DataDataInGrid", gErrhandler.LastErrMsg

End Sub


