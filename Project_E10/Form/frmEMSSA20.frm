VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA20 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7635
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7635
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEditPrice 
      Caption         =   "แก้ไขราคา"
      Height          =   375
      Left            =   7320
      TabIndex        =   32
      Top             =   7140
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   35
      Top             =   7140
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   90
      TabIndex        =   26
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1470
      TabIndex        =   27
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2850
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8955
      TabIndex        =   33
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4215
      TabIndex        =   29
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5595
      TabIndex        =   30
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdFindF101 
      Caption         =   "ค้นหา พ. 1-01"
      Height          =   375
      Left            =   7320
      TabIndex        =   31
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
      Height          =   6675
      Left            =   0
      TabIndex        =   36
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   1
         Left            =   8430
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   0
         Left            =   5940
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   300
         Left            =   3840
         TabIndex        =   1
         Top             =   240
         Width           =   315
      End
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9720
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   645
         TabIndex        =   22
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
      Begin EMS.SmartTextBox txtF122No 
         Height          =   315
         Left            =   1500
         TabIndex        =   0
         Top             =   240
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
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   9540
         TabIndex        =   8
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
         Top             =   240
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
         TabIndex        =   4
         Top             =   240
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
         TabIndex        =   7
         Top             =   660
         Width           =   6915
         _ExtentX        =   12197
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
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
         TabIndex        =   6
         Top             =   240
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
         TabIndex        =   41
         Top             =   1020
         Width           =   11475
         Begin VB.CommandButton cmdFindSupplier 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Left            =   2340
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   3390
            Width           =   345
         End
         Begin VB.ComboBox cboVAT 
            Height          =   315
            ItemData        =   "frmEMSSA20.frx":0000
            Left            =   1500
            List            =   "frmEMSSA20.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   4170
            Width           =   2940
         End
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการเสนอราคา"
            Enabled         =   0   'False
            Height          =   435
            Left            =   9270
            TabIndex        =   21
            Top             =   4590
            Width           =   1995
         End
         Begin EMS.SmartTextBox txtSuppilerAddress 
            Height          =   315
            Left            =   1500
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   3780
            Width           =   7515
            _ExtentX        =   13256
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
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   18
            Top             =   4125
            Width           =   1230
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   17
            Top             =   3750
            Width           =   1230
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   16
            Top             =   3390
            Width           =   1230
         End
         Begin EMS.SmartTextBox txtSuppilerName 
            Height          =   315
            Left            =   2715
            TabIndex        =   12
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
         Begin EMS.SmartTextBox txtSuppilerCode 
            Height          =   315
            Left            =   1500
            TabIndex        =   10
            Top             =   3390
            Width           =   825
            _ExtentX        =   1455
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            TabIndex        =   9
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
            FormatStyle(1)  =   "frmEMSSA20.frx":0004
            FormatStyle(2)  =   "frmEMSSA20.frx":0160
            FormatStyle(3)  =   "frmEMSSA20.frx":0210
            FormatStyle(4)  =   "frmEMSSA20.frx":02C4
            FormatStyle(5)  =   "frmEMSSA20.frx":039C
            FormatStyle(6)  =   "frmEMSSA20.frx":0454
            FormatStyle(7)  =   "frmEMSSA20.frx":0534
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA20.frx":0554
         End
         Begin EMS.SmartTextBox txtVatRate 
            Height          =   315
            Left            =   4455
            TabIndex        =   15
            Top             =   4170
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   19
            Top             =   3750
            Visible         =   0   'False
            Width           =   1230
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Enabled         =   0   'False
            Height          =   315
            Left            =   10035
            TabIndex        =   20
            Top             =   4125
            Visible         =   0   'False
            Width           =   1230
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            Height          =   315
            Left            =   4860
            TabIndex        =   50
            Top             =   4200
            Width           =   135
         End
         Begin VB.Label lblVat 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ภาษี"
            Height          =   195
            Left            =   1095
            TabIndex        =   51
            Top             =   4200
            Width           =   300
         End
         Begin VB.Label lblSupplierAddress 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            Height          =   195
            Left            =   1095
            TabIndex        =   47
            Top             =   3825
            Width           =   300
         End
         Begin VB.Label lblSupplier 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสผู้เสนอราคา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   345
            TabIndex        =   42
            Top             =   3435
            Width           =   1110
         End
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   49
         Top             =   660
         Width           =   810
      End
      Begin VB.Label lblF101No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-01"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8640
         TabIndex        =   48
         Top             =   720
         Width           =   855
      End
      Begin VB.Label lblF122No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประกาศสอบราคาที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   150
         TabIndex        =   46
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label lblF122Date 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4290
         TabIndex        =   45
         Top             =   240
         Width           =   585
      End
      Begin VB.Label lblBidDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เปิดซองวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6465
         TabIndex        =   44
         Top             =   240
         Width           =   870
      End
      Begin VB.Label lblBidTime 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เวลา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9150
         TabIndex        =   43
         Top             =   240
         Width           =   330
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5550
         TabIndex        =   40
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8685
         TabIndex        =   39
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2940
         TabIndex        =   38
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   37
         Top             =   6300
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   34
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
Attribute VB_Name = "frmEMSSA20"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA20"
Private Const TITLE_NAME = "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
Private Const SCREEN_ID = "EMSSA20"

Private Const MAX_SUPPLIER = 20

Public Event UnloadForm()

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

Private iModeOld As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCDetailArray As CgrdArray

Private Enum GCOL
   C_ORDER_NO = 0

   C_SUPPLIER_CODE
   C_SUPPLIER_NAME
   C_TOT_AMT_OFFER
   C_TOT_AMT_NEGO
   
   C_VAT_TYPE_DESC
   C_VAT_RATE
   
   C_FLAG_QUALIFY_DISP
   
   'Hidden Data
   C_F122_R_ID
   C_FLAG_QUALIFY
   C_SUPPLIER_ORDER_NO
   C_SUPPLIER_ID
   
   C_SUPPLIER_ADDRESS
   C_VAT_TYPE
   
   C_VAT_AMT
   
   C_TOT_AMT_NEGO_NOVAT
   C_TOT_AMT_OFFER_NOVAT
   C_TOT_AMT_NEGO_NOVAT_DISP
   C_TOT_AMT_OFFER_NOVAT_DISP
   
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   
   C_ROWS_DETAIL
   C_COUNT
End Enum

Private Enum GDCOL
   C_F122_ORDER_NO
   C_OFFICE_MAT_ID
   C_UNIT_ID
   C_QUANTITY
   
   C_COUNT
End Enum

Private mF122_DocInfo As F122_DOC_INFO_TYPE

Private Const CHECK_TRUE As String = "-1"
Private Const CHECK_FALSE As String = "0"

Private mBlnAddFromWarning As Boolean
 
'-------------------
' VAT_TYPE CONST
'-------------------
Private Enum CBO_VAT
   INC_VAT = 0
   EXC_VAT
   NO_VAT
End Enum
'-------------------
Private WithEvents frmF122_Detail As frmEMSSA21
Attribute frmF122_Detail.VB_VarHelpID = -1
Private WithEvents frmPrintPreview As frmPreview
Attribute frmPrintPreview.VB_VarHelpID = -1
Private lngSin As Long, lngSout As Long, lngRowCount As Long
Private sServiceName As String
Private pData() As String
Private clsPipe As clsPipeData
Private clsSupp As clsSupplier

Private mProcureMethodDesc As String
'-------------------------------------------------------------------------
'---------------------- ???? FROM WARNING ???? ---------------------------
'-------------------------------------------------------------------------
Public Function SetDataFromWarning(ByVal pF101Id As String, ByVal pF101No As String) As Boolean
   On Error GoTo ErrHandle
   SetDataFromWarning = False
   
   iMode = Add
   dMode = Ready
   Call ClearScreen(False)
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mF122_DocInfo.F101_ID = pF101Id
   txtF101No.Text = pF101No
   cboVat.listindex = 0
   
   cmdFindF101.Enabled = False
   
   If Not LoadData_F101 Then
      GoTo BEFORE_EXIT
   End If
   
   SetDataFromWarning = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDataFromWarning")
   Err.Raise gErrhandler.LastErrNo, "SetDataFromWarning", gErrhandler.LastErrMsg
End Function

'-------------------------------------------------------------------------
'--------------------- ???? SERVICE CALLER ???? --------------------------
'-------------------------------------------------------------------------
Private Function AddCommonVars(ByVal lngSin As Long) As Boolean
On Error GoTo ErrHandle
   Dim lRelation As Long
   Dim lDetail As Long

   Dim in_F101_ID As String
   Dim in_F122_NO As String
   Dim in_F122_DATE As String
   Dim in_BID_DATE As String
   Dim in_BID_TIME As String
   Dim in_REMARK As String
   Dim in_ORG_ID As String
   
   Dim in_H_FLAG_QUALIFY As String
   
   '/* ASSIGN SERVICE INPUT */
   in_ORG_ID = IIf(mF122_DocInfo.ORG_ID = "", gUser.ORG_ID, mF122_DocInfo.ORG_ID)
   in_F122_NO = Trim$(txtF122No.Text)
   in_F122_DATE = DateDMY2YMD(mskDate(0).Text)
   in_BID_DATE = DateDMY2YMD(mskDate(1).Text)
   in_BID_TIME = IIf(mskBid_Time.Text <> gConstMskTime, Trim$(mskBid_Time.Text), "")
   in_REMARK = Trim$(txtRemark.Text)
   in_H_FLAG_QUALIFY = IIf(mCArray.FindItem(GCOL.C_FLAG_QUALIFY, FLAG_Y) > 0, FLAG_Y, FLAG_N)
   
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", mF122_DocInfo.F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F122_NO", in_F122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F122_DATE", in_F122_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BID_DATE", in_BID_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BID_TIME", in_BID_TIME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "H_FLAG_QUALIFY", in_H_FLAG_QUALIFY) Then GoTo BEFORE_EXIT
   
   'Input Relation
   If Not SASDAddVar(gSaSc, lngSin, "ROW_RELATION", mCArray.ItemCount) Then GoTo BEFORE_EXIT

   If Not SASDAddVarPipe(gSaSc, lngSin, "F122_R_ID", mCArray, GCOL.C_F122_R_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "SUPPLIER_ID", mCArray, GCOL.C_SUPPLIER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "SUPPLIER_ORDER_NO", mCArray, GCOL.C_SUPPLIER_ORDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "FLAG_QUALIFY", mCArray, GCOL.C_FLAG_QUALIFY) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "VAT_TYPE", mCArray, GCOL.C_VAT_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "VAT_RATE", mCArray, GCOL.C_VAT_RATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "VAT_AMT", mCArray, GCOL.C_VAT_AMT) Then GoTo BEFORE_EXIT
   
   Call UpdateDetail_Count
   If Not SASDAddVarPipe(gSaSc, lngSin, "ROW_DETAIL", mCArray, GCOL.C_ROWS_DETAIL) Then GoTo BEFORE_EXIT
   
   For lRelation = 0 To mCArray.ItemCount - 1
      For lDetail = 1 To mCDetailArray.ItemCount
         If Not SASDAddVarPipe(gSaSc, lngSin, "F122_ORDER_NO[" & lRelation & "]", mCDetailArray, GDCOL.C_F122_ORDER_NO) Then GoTo BEFORE_EXIT
         If Not SASDAddVarPipe(gSaSc, lngSin, "OFFICE_MAT_ID[" & lRelation & "]", mCDetailArray, GDCOL.C_OFFICE_MAT_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVarPipe(gSaSc, lngSin, "UNIT_ID[" & lRelation & "]", mCDetailArray, GDCOL.C_UNIT_ID) Then GoTo BEFORE_EXIT
         If Not SASDAddVarPipe(gSaSc, lngSin, "QUANTITY[" & lRelation & "]", mCDetailArray, GDCOL.C_QUANTITY) Then GoTo BEFORE_EXIT
      Next lDetail
   Next lRelation

   AddCommonVars = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonVars")
Err.Raise gErrhandler.LastErrNo, "AddCommonVars", gErrhandler.LastErrMsg
End Function

Private Sub UpdateDetail_Count()
On Error GoTo ErrHandle
Dim i As Long
Dim iCount As Long

   iCount = mCDetailArray.ItemCount
   For i = 1 To mCArray.ItemCount
      mCArray(i, GCOL.C_ROWS_DETAIL) = CStr(iCount)
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDetail_Count")
   Err.Raise gErrhandler.LastErrNo, "UpdateDetail_Count", gErrhandler.LastErrMsg
End Sub

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle
   InsertData = False
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(lngSin) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_InsF122", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   InsertData = True

BEFORE_EXIT:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle
   
   UpdateData = False
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", mF122_DocInfo.F122_ID) Then GoTo BEFORE_EXIT
  
   If Not AddCommonVars(lngSin) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_UpdF122", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   UpdateData = True
  
BEFORE_EXIT:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle
   
   DeleteData = False
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F122_ID", mF122_DocInfo.F122_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", mF122_DocInfo.F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mF122_DocInfo.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_DelF122", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Vat() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   Dim lngRowCount As Long
   
   Dim in_VatDate As String

   LoadData_Vat = False
      
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(0), lblF122Date.Caption, True) Then
         GoTo BEFORE_EXIT
      End If
      in_VatDate = DateDMY2YMD(Trim$(mskDate(0).Text))
   Else
      in_VatDate = ""
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "VAT_DATE", in_VatDate) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E6_GetVat", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
      
   lngRowCount = val(gSaSc.SASDGetValue(lngSout, "ROWS"))

   'OUTPUT
   mF122_DocInfo.VAT_RATE = gSaSc.SASDGetValue(lngSout, "VAT_RATE")
   
   LoadData_Vat = True

BEFORE_EXIT:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Vat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim in_OrgID As String
   Dim out_BidTime As String
   
   LoadData = False
   
   If mF122_DocInfo.ORG_ID = "" Then
      mF122_DocInfo.ORG_ID = gUser.ORG_ID
   End If
   
   mCArray.Clear
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Trim$(mF122_DocInfo.F122_ID) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "F122_ID", Trim$(mF122_DocInfo.F122_ID)) Then GoTo BEFORE_EXIT
   ElseIf Trim$(txtF122No.Text) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "F122_NO", Trim$(txtF122No.Text)) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> F122_ID && F122_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mF122_DocInfo.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_GetF122", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(gSaSc.SASDGetValue(lngSout, row_count))

   'OUTPUT -- Header
   mF122_DocInfo.F122_ID = gSaSc.SASDGetValue(lngSout, "F122_ID")
   mF122_DocInfo.F101_ID = gSaSc.SASDGetValue(lngSout, "F101_ID")
   mF122_DocInfo.F101_DATE = gSaSc.SASDGetValue(lngSout, "F101_DATE")
   mF122_DocInfo.ORG_ID = gSaSc.SASDGetValue(lngSout, "ORG_ID")
   mF122_DocInfo.BUDGET_TYPE = gSaSc.SASDGetValue(lngSout, "BUDGET_TYPE")
   mProcureMethodDesc = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD_DESC")
  
   txtF122No.Text = gSaSc.SASDGetValue(lngSout, "F122_NO")
   txtF101No.Text = gSaSc.SASDGetValue(lngSout, "F101_NO")
   
   mskDate(0).Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "F122_DATE"), , True)
   mskDate(1).Text = ThaiDate(gSaSc.SASDGetValue(lngSout, "BID_DATE"), , True)
   
   out_BidTime = SASDGetValue(gSaSc, lngSout, "BID_TIME")
   mskBid_Time.Text = IIf(out_BidTime <> "", out_BidTime, gConstMskTime)
   txtRemark.Text = gSaSc.SASDGetValue(lngSout, "REMARK")
   mF122_DocInfo.DOC_STATUS = gSaSc.SASDGetValue(lngSout, "DOC_STATUS")
   mF122_DocInfo.FLAG_QUALIFY = gSaSc.SASDGetValue(lngSout, "FLAG_QUALIFY")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))

   'OUTPUT -- Relations
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   
   ReDim pData(GCOL.C_COUNT) As String
   Set clsPipe = New clsPipeData
   With clsPipe
   
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_F122_R_ID, "F122_R_ID")
      Call .SetValue(GCOL.C_FLAG_QUALIFY, "FLAG_QUALIFY_D")
      Call .SetValue(GCOL.C_SUPPLIER_ORDER_NO, "SUPPLIER_ORDER_NO")
      Call .SetValue(GCOL.C_SUPPLIER_ID, "SUPPLIER_ID")
      Call .SetValue(GCOL.C_SUPPLIER_CODE, "SUPPLIER_CODE")
      Call .SetValue(GCOL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call .SetValue(GCOL.C_SUPPLIER_ADDRESS, "SUPPLIER_ADDRESS")
      Call .SetValue(GCOL.C_TOT_AMT_NEGO, "TOT_AMT_NEGO")
      Call .SetValue(GCOL.C_TOT_AMT_NEGO_NOVAT, "TOT_AMT_NEGO_NOVAT")
      Call .SetValue(GCOL.C_TOT_AMT_OFFER, "TOT_AMT_OFFER")
      Call .SetValue(GCOL.C_TOT_AMT_OFFER_NOVAT, "TOT_AMT_OFFER_NOVAT")
      Call .SetValue(GCOL.C_VAT_AMT, "VAT_AMT")
      Call .SetValue(GCOL.C_VAT_RATE, "VAT_RATE")
      Call .SetValue(GCOL.C_VAT_TYPE, "VAT_TYPE")
      Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(GCOL.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(GCOL.C_UPDATE_DATETIME, "UPDATE_DATETIME")

      For i = 1 To lngRowCount
         pData(GCOL.C_ORDER_NO) = CStr(i)
      
         pData(GCOL.C_F122_R_ID) = .GetValue(GCOL.C_F122_R_ID)
         pData(GCOL.C_FLAG_QUALIFY) = .GetValue(GCOL.C_FLAG_QUALIFY)
         pData(GCOL.C_SUPPLIER_ORDER_NO) = .GetValue(GCOL.C_SUPPLIER_ORDER_NO)
         pData(GCOL.C_SUPPLIER_ID) = .GetValue(GCOL.C_SUPPLIER_ID)
         pData(GCOL.C_SUPPLIER_CODE) = .GetValue(GCOL.C_SUPPLIER_CODE)
         pData(GCOL.C_SUPPLIER_NAME) = .GetValue(GCOL.C_SUPPLIER_NAME)
         pData(GCOL.C_SUPPLIER_ADDRESS) = .GetValue(GCOL.C_SUPPLIER_ADDRESS)
         pData(GCOL.C_TOT_AMT_NEGO) = .GetValue(GCOL.C_TOT_AMT_NEGO)
         pData(GCOL.C_TOT_AMT_NEGO_NOVAT) = .GetValue(GCOL.C_TOT_AMT_NEGO_NOVAT)
         pData(GCOL.C_TOT_AMT_OFFER) = .GetValue(GCOL.C_TOT_AMT_OFFER)
         pData(GCOL.C_TOT_AMT_OFFER_NOVAT) = .GetValue(GCOL.C_TOT_AMT_OFFER_NOVAT)
         pData(GCOL.C_VAT_AMT) = .GetValue(GCOL.C_VAT_AMT)
         pData(GCOL.C_VAT_RATE) = .GetValue(GCOL.C_VAT_RATE)
         pData(GCOL.C_VAT_TYPE) = .GetValue(GCOL.C_VAT_TYPE)
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATETIME) = .GetValue(GCOL.C_CREATE_DATETIME)
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATETIME) = .GetValue(GCOL.C_UPDATE_DATETIME)
         
         'Decode Zone
         Select Case pData(GCOL.C_VAT_TYPE)
            Case VAT_TYPE_INCLUDE_VAT
               pData(GCOL.C_TOT_AMT_OFFER) = Format_Number(pData(GCOL.C_TOT_AMT_OFFER))
               pData(GCOL.C_TOT_AMT_NEGO) = Format_Number(pData(GCOL.C_TOT_AMT_NEGO))
            Case VAT_TYPE_EXCLUDE_VAT, VAT_TYPE_NO_VAT
               pData(GCOL.C_TOT_AMT_OFFER) = Format_Number(pData(GCOL.C_TOT_AMT_OFFER_NOVAT))
               pData(GCOL.C_TOT_AMT_NEGO) = Format_Number(pData(GCOL.C_TOT_AMT_NEGO_NOVAT))
         End Select
                  
         pData(GCOL.C_FLAG_QUALIFY_DISP) = IIf(pData(GCOL.C_FLAG_QUALIFY) = FLAG_Y, CHECK_TRUE, CHECK_FALSE)
         pData(GCOL.C_VAT_TYPE_DESC) = DecodeVatType_to_Grid(pData(GCOL.C_VAT_TYPE))

         mCArray.Add pData
      Next i
   End With
   
   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_F101() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long

   '--- Really Important
   If mCDetailArray Is Nothing Then
      Set mCDetailArray = New CgrdArray
   End If
   
   mCDetailArray.init (GDCOL.C_COUNT)
   mCDetailArray.Clear
   
   If mF122_DocInfo.ORG_ID = "" Then
      mF122_DocInfo.ORG_ID = gUser.ORG_ID
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", mF122_DocInfo.F101_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mF122_DocInfo.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E10_GetF101", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   mF122_DocInfo.F101_ID = Trim$(SASDGetValue(gSaSc, lngSout, "F101_ID"))
   mF122_DocInfo.F101_DATE = Trim$(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   txtF101No.Text = Trim$(SASDGetValue(gSaSc, lngSout, "F101_NO"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   ReDim pData(GDCOL.C_COUNT) As String
   Set clsPipe = New clsPipeData
   With clsPipe
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GDCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GDCOL.C_F122_ORDER_NO, "F101_ORDER_N")
      Call .SetValue(GDCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GDCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GDCOL.C_QUANTITY, "QUANTITY")
   
      For i = 1 To lngRowCount
      
         pData(GDCOL.C_F122_ORDER_NO) = .GetValue(GDCOL.C_F122_ORDER_NO)
         pData(GDCOL.C_OFFICE_MAT_ID) = .GetValue(GDCOL.C_OFFICE_MAT_ID)
         pData(GDCOL.C_UNIT_ID) = .GetValue(GDCOL.C_UNIT_ID)
         pData(GDCOL.C_QUANTITY) = .GetValue(GDCOL.C_QUANTITY)
         
         mCDetailArray.Add pData
      Next i
   End With
   
   LoadData_F101 = True
   
BEFORE_EXIT:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_F101")
   Err.Raise gErrhandler.LastErrNo, "LoadData_F101", gErrhandler.LastErrMsg
End Function

'-------------------------------------------------------------------------
'------------------------ ???? FUNCTIONS ???? ----------------------------
'-------------------------------------------------------------------------
Private Function IsMinimumPrice(ByVal iRow As Long) As Boolean
On Error GoTo ErrHandle
Dim dMinPrice As Double
Dim i As Long

   dMinPrice = 0
   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_TOT_AMT_NEGO_NOVAT) < dMinPrice Or dMinPrice = 0 Then
         dMinPrice = val(UnFormat_Number(mCArray(i, GCOL.C_TOT_AMT_NEGO_NOVAT)))
      End If
   Next i
   
   IsMinimumPrice = val(UnFormat_Number(mCArray(iRow, GCOL.C_TOT_AMT_NEGO_NOVAT))) <= dMinPrice

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsMinimumPrice")
   Err.Raise gErrhandler.LastErrNo, "IsMinimumPrice", gErrhandler.LastErrMsg
End Function

Private Sub ClearDetail()
   On Error GoTo ErrHandle
   
   txtSuppilerCode.Text = ""
   txtSuppilerCode.tag = ""
   txtSuppilerCode.id = ""
   txtSuppilerName.Text = ""
   txtSuppilerAddress.Text = ""
   
   cboVat.listindex = -1
   txtVatRate.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ClearFlagQualify() As Boolean
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCArray.ItemCount
      mCArray(i, GCOL.C_FLAG_QUALIFY_DISP) = CHECK_FALSE
      mCArray(i, GCOL.C_FLAG_QUALIFY) = FLAG_N
   Next i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFlagQualify")
   Err.Raise gErrhandler.LastErrNo, "ClearFlagQualify", gErrhandler.LastErrMsg
End Function

Private Sub ClearGrid()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind

   Call ClearDetail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(ByVal bClearID As Boolean, Optional ByVal bClearDocNo As Boolean)
On Error GoTo ErrHandle

   If bClearID Then
      mF122_DocInfo.F122_ID = ""
   End If
   
   If bClearDocNo Then
      txtF122No.Text = ""
   End If
   
   With mF122_DocInfo
      .F101_ID = ""
      .F101_DATE = ""
      .ORG_ID = ""
      .BUDGET_TYPE = ""

      .VAT_TYPE = ""
      .VAT_RATE = ""
      .DOC_STATUS = ""
      .FLAG_QUALIFY = ""
   End With
   
   If Not mCDetailArray Is Nothing Then Set mCDetailArray = Nothing

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskBid_Time.Text = gConstMskTime
   txtRemark.Text = ""
   txtF101No.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Function DecodeVatType_to_Grid(ByVal pVatTypeCode As String) As String
On Error GoTo ErrHandle
   
   'CODE -> DESC[SHORT]
   
   Select Case pVatTypeCode
      Case VAT_TYPE_INCLUDE_VAT
         DecodeVatType_to_Grid = VAT_TYPE_INC_VAT_DESC
      Case VAT_TYPE_EXCLUDE_VAT
         DecodeVatType_to_Grid = VAT_TYPE_EXC_VAT_DESC
      Case VAT_TYPE_NO_VAT
         DecodeVatType_to_Grid = VAT_TYPE_NO_VAT_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeVatType_to_Grid")
   Err.Raise gErrhandler.LastErrNo, "DecodeVatType_to_Grid", gErrhandler.LastErrMsg
End Function

Private Function EncodeVatType_fr_Grid(ByVal pVatTypeDesc As String) As String
On Error GoTo ErrHandle

   'DESC[FULL] -> DESC[SHORT]

   Select Case pVatTypeDesc
      Case VAT_TYPE_INCLUDE_VAT_DESC
         EncodeVatType_fr_Grid = VAT_TYPE_INC_VAT_DESC
      Case VAT_TYPE_EXCLUDE_VAT_DESC
         EncodeVatType_fr_Grid = VAT_TYPE_EXC_VAT_DESC
      Case VAT_TYPE_NO_VAT_DESC
         EncodeVatType_fr_Grid = VAT_TYPE_NO_VAT_DESC
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeVatType_fr_Grid")
   Err.Raise gErrhandler.LastErrNo, "EncodeVatType_fr_Grid", gErrhandler.LastErrMsg
End Function


Private Function DecodeVatType_to_Combo(ByVal pVatTypeCode As String) As String
On Error GoTo ErrHandle

   'CODE -> DESC[FULL]

   Select Case pVatTypeCode
      Case VAT_TYPE_INCLUDE_VAT
         DecodeVatType_to_Combo = VAT_TYPE_INCLUDE_VAT_DESC
      Case VAT_TYPE_EXCLUDE_VAT
         DecodeVatType_to_Combo = VAT_TYPE_EXCLUDE_VAT_DESC
      Case VAT_TYPE_NO_VAT
         DecodeVatType_to_Combo = VAT_TYPE_NO_VAT_DESC
      Case Else
         DecodeVatType_to_Combo = VAT_TYPE_INCLUDE_VAT_DESC
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeVatType_to_Combo")
   Err.Raise gErrhandler.LastErrNo, "DecodeVatType_to_Combo", gErrhandler.LastErrMsg
End Function

Private Function EncodeVatType_fr_Combo(ByVal cboVatTypeDesc As String) As String
On Error GoTo ErrHandle
   
   'DESC[FULL] -> CODE
   
   Select Case cboVatTypeDesc
      Case VAT_TYPE_INCLUDE_VAT_DESC
         EncodeVatType_fr_Combo = VAT_TYPE_INCLUDE_VAT
      Case VAT_TYPE_EXCLUDE_VAT_DESC
         EncodeVatType_fr_Combo = VAT_TYPE_EXCLUDE_VAT
      Case VAT_TYPE_NO_VAT_DESC
         EncodeVatType_fr_Combo = VAT_TYPE_NO_VAT
      Case Else
         EncodeVatType_fr_Combo = VAT_TYPE_INCLUDE_VAT
   End Select
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeVatType_fr_Combo")
   Err.Raise gErrhandler.LastErrNo, "EncodeVatType_fr_Combo", gErrhandler.LastErrMsg
End Function

Private Sub DoSearchF122()
On Error GoTo ErrHandle

   Dim frm As frmEMSSA53
   Set frm = New frmEMSSA53
   
   frm.Show vbModal, Me
   If frm.DialogResult = vbCancel Then GoTo BEFORE_EXIT
   
   mF122_DocInfo.F122_ID = frm.gF122_ID
   
   If Not LoadData Then GoTo BEFORE_EXIT
   If Not LoadData_F101 Then GoTo BEFORE_EXIT
   Call FillDetail

   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   Call Unload(frm)
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call Unload(frm)
   Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DoSearchF122")
   Err.Raise gErrhandler.LastErrNo, "DoSearchF122", gErrhandler.LastErrMsg
End Sub

Private Function DoShowDetail(bReadOnly As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim iRow As Long
   iRow = grdData.RowIndex(grdData.row)
   
   Set frmF122_Detail = New frmEMSSA21
   
   frmF122_Detail.lF122_ID = mF122_DocInfo.F122_ID
   frmF122_Detail.lSUPPLIER_ID = mCArray(iRow, GCOL.C_SUPPLIER_ID)
   frmF122_Detail.lDETAIL_DATA = mCArray.RowData(iRow)
   frmF122_Detail.lREAD_ONLY = bReadOnly
   
   Call Load(frmF122_Detail)
   If frmF122_Detail.LoadData Then
      Call Openform_Child(frmF122_Detail, frmMain.hwnd, True)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoShowDetail")
   Err.Raise gErrhandler.LastErrNo, "DoShowDetail", gErrhandler.LastErrMsg
End Function

Private Sub FillDetail()
   On Error GoTo ErrHandle
   
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.row)
   Dim blnFlagQualify As Boolean
   
   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   If mCArray.ItemCount = 0 Then
      Call ClearDetail
      GoTo BEFORE_EXIT
   End If
   
   txtSuppilerCode.id = mCArray(iRow, GCOL.C_SUPPLIER_ID)
   txtSuppilerCode.tag = mCArray(iRow, GCOL.C_SUPPLIER_ID)
   txtSuppilerCode.Text = mCArray(iRow, GCOL.C_SUPPLIER_CODE)
   txtSuppilerName.Text = mCArray(iRow, GCOL.C_SUPPLIER_NAME)
   txtSuppilerAddress.Text = mCArray(iRow, GCOL.C_SUPPLIER_ADDRESS)

   cboVat.Text = DecodeVatType_to_Combo(mCArray(iRow, GCOL.C_VAT_TYPE))
   
   txtVatRate.Text = mCArray(iRow, GCOL.C_VAT_RATE)
   mF122_DocInfo.VAT_RATE = mCArray(iRow, GCOL.C_VAT_RATE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlPersmission()
On Error GoTo ErrHandle

   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdFind.tag = "SEARCH"
   cmdFindSupplier.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdEditPrice.tag = "EDIT_PRICE"
   cmdEditDetail.tag = "EDIT"
   
   Call SetTagPermission(Me, SCREEN_ID, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlPersmission")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlPersmission", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   cboVat.Clear
   cboVat.AddItem VAT_TYPE_INCLUDE_VAT_DESC ' ("อยู่ในระบบ VAT ราคารวม VAT") 'V
   cboVat.AddItem VAT_TYPE_EXCLUDE_VAT_DESC '("อยู่ในระบบ VAT ราคาไม่รวม VAT") 'E
   cboVat.AddItem VAT_TYPE_NO_VAT_DESC '("ไม่อยู่ในระบบ VAT") 'N

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim lCol As Long
   Dim gxCol() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(gxCol, lCol, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(gxCol, lCol, jgexText, jgexEditNone, "รหัสผู้เสนอราคา", 2, jgexAlignCenter) 'SUPPLIER_CODE
   Call AddGridColumn(gxCol, lCol, jgexText, jgexEditNone, "ชื่อผู้เสนอราคา", 3, jgexAlignLeft) 'SUPPLIER_NAME
   Call AddGridColumn(gxCol, lCol, jgexText, jgexEditNone, "ราคาเสนอ(รวม)", 2, jgexAlignRight)  'TOTAL_OFFER_PRICE
   Call AddGridColumn(gxCol, lCol, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว(รวม)", 2, jgexAlignRight) 'TOTAL_NEGO_PRICE
   Call AddGridColumn(gxCol, lCol, jgexText, jgexEditNone, "ภาษี", 2, jgexAlignLeft) 'VAT_TYPE_NAME
   Call AddGridColumn(gxCol, lCol, jgexText, jgexEditNone, "VAT", 1, jgexAlignRight)  'VAT_RATE
   Call AddGridColumn(gxCol, lCol, jgexCheckBox, jgexEditNone, "ร้านที่ตกลงซื้อ", 2, jgexAlignCenter) 'FLAG_QUALIFY_DISP

   m_TotalWidth = 16

   Call CrateGrid(grdData, gxCol, m_TotalWidth)

   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   With grdData.Columns
      .Item(1).Width = 750
      .Item(2).Width = 1245
      .Item(3).Width = 2355
      .Item(4).Width = 1230
      .Item(5).Width = 1710
      .Item(6).Width = 1455
      .Item(7).Width = 735
      .Item(8).Width = 1455
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitUI()
On Error GoTo ErrHandle

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   cmdEditPrice.top = cmdFindF101.top
   cmdExit.top = cmdCancel.top

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitUI")
   Err.Raise gErrhandler.LastErrNo, "InitUI", gErrhandler.LastErrMsg
End Sub

Private Function InsertData_Detail() As Boolean
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim i As Long
   
   InsertData_Detail = False

   ReDim pDataChild(GCOL.C_COUNT - 1) As String
   iRow = grdData.ItemCount
         
   If mCArray.FindItem(GCOL.C_SUPPLIER_ID, txtSuppilerCode.id) > 0 Then
      Call MsgBox(GetMsg(Duplicate_Data, "ผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
    
   pDataChild(GCOL.C_SUPPLIER_ID) = txtSuppilerCode.id
   pDataChild(GCOL.C_SUPPLIER_CODE) = Trim$(txtSuppilerCode.Text)
   pDataChild(GCOL.C_SUPPLIER_NAME) = Trim$(txtSuppilerName.Text)
   pDataChild(GCOL.C_SUPPLIER_ADDRESS) = Trim$(txtSuppilerAddress.Text)
   pDataChild(GCOL.C_TOT_AMT_OFFER) = "0.00"
   pDataChild(GCOL.C_TOT_AMT_NEGO) = "0.00"
   pDataChild(GCOL.C_TOT_AMT_OFFER_NOVAT_DISP) = "0.00"
   pDataChild(GCOL.C_TOT_AMT_NEGO_NOVAT_DISP) = "0.00"
   
   pDataChild(GCOL.C_FLAG_QUALIFY_DISP) = CHECK_FALSE
   pDataChild(GCOL.C_FLAG_QUALIFY) = FLAG_N
   
   mF122_DocInfo.VAT_TYPE = EncodeVatType_fr_Combo(cboVat.Text)
   
   pDataChild(GCOL.C_VAT_TYPE) = mF122_DocInfo.VAT_TYPE
   pDataChild(GCOL.C_VAT_TYPE_DESC) = EncodeVatType_fr_Grid(cboVat.Text)
   pDataChild(GCOL.C_VAT_RATE) = Trim$(txtVatRate.Text)
         
   Call mCArray.Add(pDataChild)
   Call ReorderSeq
   
   mCGridEx.Rebind
   grdData.row = mCArray.ItemCount
   
   InsertData_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData_Detail")
   Err.Raise gErrhandler.LastErrNo, "InsertData_Detail", gErrhandler.LastErrMsg
End Function

Private Sub ReorderSeq()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCArray.ItemCount
      mCArray(i, GCOL.C_ORDER_NO) = CStr(i)
      mCArray(i, GCOL.C_SUPPLIER_ORDER_NO) = CStr(i)
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReorderSeq")
   Err.Raise gErrhandler.LastErrNo, "ReorderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ByVal enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim bGridHasData As Boolean: bGridHasData = (mCArray.ItemCount > 0)
   Dim bGridHasNoData As Boolean: bGridHasNoData = (mCArray.ItemCount = 0)
   Dim bFlagQualify As Boolean
   
   grdData.Enabled = True
   
   Select Case enScrMode
   
      Case Enum_ScrMode.Initial
      
         txtSuppilerCode.Locked = True
         cmdFindSupplier.Enabled = False
         
         cboVat.Enabled = False
         txtVatRate.Locked = True
         
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = True: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False

      Case Enum_ScrMode.Ready
         cmdAddDetail.Visible = True
         cmdEditDetail.Visible = True
         cmdDeleteDetail.Visible = True
         
         cmdSaveDetail.Visible = False
         cmdCancelDetail.Visible = False
         
         If iMode = Edit Then
            If mCArray.FindItem(GCOL.C_FLAG_QUALIFY, FLAG_Y) > 0 Then
               bFlagQualify = True
            End If
            
            If bFlagQualify Then
               cmdAddDetail.Enabled = False
               cmdEditDetail.Enabled = False
               cmdDeleteDetail.Enabled = False
                     
               txtSuppilerCode.Locked = True
               cmdFindSupplier.Enabled = False
               cboVat.Enabled = False
               txtVatRate.Locked = True
            Else
               Dim iRow As Long: iRow = grdData.RowIndex(grdData.row)
               Dim str_totAmtNego As String
               Dim str_totNegoOffer As String
               str_totAmtNego = mCArray(iRow, GCOL.C_TOT_AMT_NEGO)
               str_totAmtNego = IIf(str_totAmtNego <> "", str_totAmtNego, "0")
               str_totNegoOffer = mCArray(iRow, GCOL.C_TOT_AMT_OFFER)
               str_totNegoOffer = IIf(str_totNegoOffer <> "", str_totNegoOffer, "0")
               If CDbl(str_totNegoOffer) > 0 Or _
                  CDbl(str_totAmtNego) > 0 Then
                  
                  cmdAddDetail.Enabled = True
                  cmdEditDetail.Enabled = False
                  cmdDeleteDetail.Enabled = False
                        
                  txtSuppilerCode.Locked = True
                  cmdFindSupplier.Enabled = False
                  cboVat.Enabled = False
                  txtVatRate.Locked = True
               Else
                  cmdAddDetail.Enabled = True
                  cmdEditDetail.Enabled = True
                  cmdDeleteDetail.Enabled = True
                        
                  txtSuppilerCode.Locked = False
                  cmdFindSupplier.Enabled = True
                  cboVat.Enabled = True
                  txtVatRate.Locked = False
               End If
            End If
         Else
            txtSuppilerCode.Locked = bGridHasNoData
            cmdFindSupplier.Enabled = Not bGridHasNoData
            
            cboVat.Enabled = Not bGridHasNoData
            txtVatRate.Locked = bGridHasNoData
            
            cmdAddDetail.Visible = True: cmdAddDetail.Enabled = True
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = bGridHasData
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = bGridHasData
            
            cmdSaveDetail.Visible = False
            cmdCancelDetail.Visible = False
         End If
      
      Case Enum_ScrMode.Add
         grdData.Enabled = False
      
         txtSuppilerCode.Locked = False
         cmdFindSupplier.Enabled = True
         
         cboVat.Enabled = True
         txtVatRate.Locked = False
         
         cmdAddDetail.Visible = True: cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Visible = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Visible = True
   
   End Select
   
   txtSuppilerAddress.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ByVal enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case enScrMode
   
      Case Enum_ScrMode.Initial
         txtF122No.Locked = False
         cmdFind.Enabled = cBoolTag(cmdFind.tag)
         
         cmdDetail.Enabled = False
         
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         
         mskBid_Time.Enabled = False
         
         txtRemark.Locked = True
         
         grdData.Enabled = False
         grdData.AllowEdit = False
         
         cmdFindF101.Visible = False
         cmdFindF101.Enabled = False
      
         cmdEditPrice.Visible = False
         cmdEditPrice.Enabled = False
         
      Case Enum_ScrMode.Ready
         txtF122No.Locked = False
         cmdFind.Enabled = cBoolTag(cmdFind.tag)
         
         cmdDetail.Enabled = True
         
         mskDate(0).Enabled = False
         cmdDate(0).Enabled = False
         mskDate(1).Enabled = False
         cmdDate(1).Enabled = False
         
         mskBid_Time.Enabled = False
         
         txtRemark.Locked = True
         
         grdData.Enabled = True
         grdData.AllowEdit = False
         
         cmdFindF101.Visible = False
         cmdFindF101.Enabled = False
         
         cmdEditPrice.Visible = IIf(mF122_DocInfo.DOC_STATUS = "N", True, False)
         cmdEditPrice.Enabled = cmdEditPrice.Visible And cBoolTag(cmdEditPrice.tag)
      
      Case Enum_ScrMode.Add
         txtF122No.Locked = False
         cmdFind.Enabled = False
         
         cmdDetail.Enabled = False
         
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         
         mskBid_Time.Enabled = True
         
         txtRemark.Locked = False
         
         grdData.Enabled = True
         grdData.AllowEdit = False
         
         cmdFindF101.Visible = True
         cmdFindF101.Enabled = True
         
         cmdEditPrice.Visible = False
         cmdEditPrice.Enabled = False
         
      Case Enum_ScrMode.Edit
         txtF122No.Locked = False
         cmdFind.Enabled = False
         
         cmdDetail.Enabled = False
         
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         
         mskBid_Time.Enabled = True
         
         txtRemark.Locked = False
         
         grdData.Enabled = True
         grdData.AllowEdit = True
         
         cmdFindF101.Visible = False
         cmdFindF101.Enabled = False
         
         cmdEditPrice.Visible = False
         cmdEditPrice.Enabled = False
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function UpdateData_Detail() As Boolean
On Error GoTo ErrHandle
Dim iRow As Long

   iRow = grdData.RowIndex(grdData.row)
      
   mCArray(iRow, GCOL.C_SUPPLIER_ID) = Trim$(txtSuppilerCode.id)
   mCArray(iRow, GCOL.C_SUPPLIER_CODE) = Trim$(txtSuppilerCode.Text)
   mCArray(iRow, GCOL.C_SUPPLIER_NAME) = Trim$(txtSuppilerName.Text)
   mCArray(iRow, GCOL.C_SUPPLIER_ADDRESS) = Trim$(txtSuppilerAddress.Text)
   
   mCArray(iRow, GCOL.C_VAT_TYPE) = EncodeVatType_fr_Combo(cboVat.Text)
   mCArray(iRow, GCOL.C_VAT_TYPE_DESC) = EncodeVatType_fr_Grid(cboVat.Text)

   mCArray(iRow, GCOL.C_VAT_RATE) = Trim$(txtVatRate.Text)
   
   Call ReorderSeq
   Call UpdateVatAmount
   
   Call mCGridEx.RefreshRowIndex(iRow)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData_Detail")
   Err.Raise gErrhandler.LastErrNo, "UpdateData_Detail", gErrhandler.LastErrMsg
End Function

Private Sub UpdateVatAmount()
   On Error GoTo ErrHandle
   Dim strSHOW_OFFER As String
   Dim strSHOW_NEGO As String
   Dim iRow As Long

   iRow = grdData.row
     
   strSHOW_OFFER = mCArray(iRow, GCOL.C_TOT_AMT_OFFER)
   strSHOW_NEGO = mCArray(iRow, GCOL.C_TOT_AMT_NEGO)
    
   If cboVat.listindex = CBO_VAT.INC_VAT Then 'V
      mCArray(iRow, GCOL.C_TOT_AMT_OFFER_NOVAT) = Format_Number(((strSHOW_OFFER * 100) / (100 + (Trim$(txtVatRate.Text)))), 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_NEGO_NOVAT) = Format_Number((((strSHOW_NEGO) * 100) / (100 + (Trim$(txtVatRate.Text)))), 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_OFFER) = Format_Number(strSHOW_OFFER, 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_NEGO) = Format_Number(strSHOW_NEGO, 2, True)
   ElseIf cboVat.listindex = CBO_VAT.EXC_VAT Then 'E
      mCArray(iRow, GCOL.C_TOT_AMT_OFFER_NOVAT) = Format_Number(strSHOW_OFFER, 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_NEGO_NOVAT) = Format_Number(strSHOW_NEGO, 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_OFFER) = Format_Number(((strSHOW_OFFER) + (((strSHOW_OFFER) * (Trim$(txtVatRate.Text))) / 100)), 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_NEGO) = Format_Number(((strSHOW_NEGO) + (((strSHOW_NEGO) * (Trim$(txtVatRate.Text))) / 100)), 2, True)
   ElseIf cboVat.listindex = CBO_VAT.NO_VAT Then 'N
      mCArray(iRow, GCOL.C_TOT_AMT_OFFER_NOVAT) = Format_Number(strSHOW_OFFER, 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_NEGO_NOVAT) = Format_Number(strSHOW_NEGO, 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_OFFER) = Format_Number(strSHOW_OFFER, 2, True)
      mCArray(iRow, GCOL.C_TOT_AMT_NEGO) = Format_Number(strSHOW_NEGO, 2, True)
   End If
        
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateVatAmount")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg

End Sub

Private Function Validate_Detail() As Boolean
   On Error GoTo ErrHandle
   
   If Not Validate_SupplierNo Then GoTo BEFORE_EXIT
   
   If cboVat.listindex = 0 Or cboVat.listindex = 1 Then
      If txtVatRate.Text = "" Then
         Call MsgBox(GetMsg(Missing_Data, "ภาษี"), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         With txtVatRate
            If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
   End If
    
   If Not IsNumeric(Trim$(txtVatRate.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ภาษี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      With txtVatRate
        If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtSuppilerCode.id) = "" Then
      If mF122_DocInfo.ORG_ID = "" Then
         mF122_DocInfo.ORG_ID = gUser.ORG_ID
      End If
      Set clsSupp = New clsSupplier
      If Not GetSupplier(mF122_DocInfo.ORG_ID, txtSuppilerCode, txtSuppilerName, clsSupp) Then
         GoTo BEFORE_EXIT
      End If
      txtSuppilerAddress.Text = clsSupp.P_ADDRESS
   End If
   
   ' ตรวจสอบผู้เสนอราคาซ้ำ
   Dim iRowSupplier As Long
   iRowSupplier = mCArray.FindItem(GCOL.C_SUPPLIER_ID, txtSuppilerCode.id)
   If Not iRowSupplier = 0 Then
      If dMode = Ready And iRowSupplier <> grdData.RowIndex(grdData.row) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "ผู้เสนอราคา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         With txtSuppilerCode
           If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mCArray.ItemCount >= MAX_SUPPLIER Then
      MsgBox "จำนวนผู้เสนอราคาครบแล้ว", vbOKOnly + vbInformation, MSG_TITLE_INFORMATION
      mLock.UnlockUI
      With txtSuppilerCode
         If .Visible And .Enabled Then .SetFocus
      End With
   End If
   
   Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Function Validate_DocNo() As Boolean
On Error GoTo ErrHandle

   Validate_DocNo = False

   If Trim$(txtF122No.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblF122No.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF122No.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Validate_Master = False
   
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
      
   If mF122_DocInfo.F101_ID = "" Then
      Call MsgBox("กรุณาเลือกเลขที่ พ.1-01", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdFindF101.Enabled And cmdFindF101.Visible Then
         cmdFindF101.SetFocus
      Else
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Dim strF101Date As String
   strF101Date = " (" & ThaiDate(mF122_DocInfo.F101_DATE) & ")"
   If Not Validate_Date_MaskEd(mskDate(0), lblF122Date.Caption, True) Then
      mLock.UnlockUI
      mskDate(0).Enabled = True
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not AccValidate_Date_Compare(mskDate(0).Text, ThaiDate(mF122_DocInfo.F101_DATE), lblF122Date.Caption, "วันที่ พ.1-01", DATECMP_LESSER, strF101Date) Then
         mLock.UnlockUI
         With mskDate(0)
           If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
   End If

   If Not Validate_Date(mskDate(1).Text, True, , lblBidDate.Caption, , False) Then
      mLock.UnlockUI
      mskDate(1).Enabled = True
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not AccValidate_Date_Compare(mskDate(1).Text, ThaiDate(mF122_DocInfo.F101_DATE), lblBidDate.Caption, "วันที่ พ.1-01", DATECMP_LESSER, strF101Date) Then
         mLock.UnlockUI
         With mskDate(1)
           If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskBid_Time.Text) <> gConstMskTime Then
      If Not Validate_Time(mskBid_Time, False, "เวลาประมูล", False) Then
         Call MsgBox("รูปแบบของเวลาไม่ถูกต้อง", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         With mskBid_Time
            If .Visible And .Enabled Then .SetFocus
         End With
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtF101No.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblF101No.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF101No.SetFocus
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
   
   Dim iRowFlagQ As Long
   iRowFlagQ = mCArray.FindItem(GCOL.C_FLAG_QUALIFY, FLAG_Y)
   If iRowFlagQ > 0 Then
      If Not IsMinimumPrice(iRowFlagQ) Then
         If MsgBox("ผู้เสนอราคาที่เลือก ไม่ใช่ผู้เสนอราคาต่ำสุด ต้องการดำเนินการต่อหรือไม่", _
            vbYesNo + vbExclamation, MSG_TITLE_EXCLAMATION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   Validate_Master = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function Validate_SupplierNo() As Boolean
On Error GoTo ErrHandle

   Validate_SupplierNo = False

   If Trim$(txtSuppilerCode.Text) = "" Then
      MsgBox GetMsg(Missing_Data, "รหัสผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      With txtSuppilerCode
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(Trim$(txtSuppilerCode.Text), "รหัสผู้เสนอราคา", 4, 4, True, True) Then
      mLock.UnlockUI
      With txtSuppilerCode
        If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   Validate_SupplierNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_SupplierNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_SupplierNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_Time(ByVal pData As String, Optional ByVal isRequire As Boolean, Optional ByVal pCaption As String, Optional ByVal showErrMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim hh As Integer
Dim mm As Integer
Dim ss As Integer
Dim lenData As Integer

   Validate_Time = False
   If Not isRequire Then
      If Trim$(pData) = gConstMskTimeColon Or Trim$(pData) = "" Then
         Validate_Time = True
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(pData) = gConstMskTimeColon Or Trim$(pData) = "" Then
         If showErrMsg Then Call GetResMsg(0, GetMsg(Missing_Data, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   lenData = Len(pData)
   If lenData = 5 Or lenData = 8 Then
      hh = val(Mid$(pData, 1, 2))
      mm = val(Mid$(pData, 4, 2))
      If lenData = 8 Then
         ss = val(Mid$(pData, 7, 2))
      End If
   Else
      If showErrMsg Then
         Call GetResMsg(0, GetMsg(Invalid_Data, _
            "รูปแบบ" & pCaption, vbNewLine & ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not (hh >= 0 And hh <= 23) Then
      If showErrMsg Then
         Call GetResMsg(0, GetMsg(Invalid_Data, _
            pCaption, vbNewLine & "ข้อมูลชั่วโมงต้องอยู่ระหว่าง 00 - 23"), , _
            vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not (mm >= 0 And mm <= 59) Then
      If showErrMsg Then
         Call GetResMsg(0, GetMsg(Invalid_Data, _
            pCaption, vbNewLine & "ข้อมูลนาทีต้องอยู่ระหว่าง 00 - 59"), , _
            vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      GoTo BEFORE_EXIT
   End If
   
   If lenData = 8 Then
      If Not (ss >= 0 And ss <= 59) Then
         If showErrMsg Then
            Call GetResMsg(0, GetMsg(Invalid_Data, _
               pCaption, vbNewLine & "ข้อมูลวินาทีต้องอยู่ระหว่าง 00 - 59"), , _
               vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_Time = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Time")
   Err.Raise gErrhandler.LastErrNo, "Validate_Time", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   '!!! Must Call InitCtrlPersmission Before InitForm_Stype !!!
   Call InitCtrlPersmission
   Call InitForm_Style(Me, True, True)
   Call InitUI
   Call InitData
   Call InitGrid
   
   Call ClearScreen(True, True)
   Call ClearGrid
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   With txtF122No
      If .Visible And .Enabled Then .SetFocus
   End With
      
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
   
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCDetailArray Is Nothing Then Set mCDetailArray = Nothing
   If Not clsPipe Is Nothing Then Set clsPipe = Nothing
   If Not clsSupp Is Nothing Then Set clsSupp = Nothing
   If Not frmEMSSA20 Is Nothing Then Set frmEMSSA20 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVAT_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
    
   If Not (iMode = Add Or iMode = Edit) Then GoTo BEFORE_EXIT
   
   If cboVat.listindex = 2 Then
      txtVatRate.Text = "0"
      txtVatRate.Locked = True
   Else
      txtVatRate.Locked = False
      If Not LoadData_Vat Then
         If mskDate(0).Text <> gConstMskDate Then
            txtVatRate.Text = "0"
         End If
      Else
         If Trim$(txtVatRate.Text) = "" Or Trim$(txtVatRate.Text) = "0" Then
            txtVatRate.Text = mF122_DocInfo.VAT_RATE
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

Private Sub cmdAddDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearDetail
   dMode = Add
   Call SetDetailMode(dMode)
     
   cboVat.listindex = CBO_VAT.INC_VAT
     
   Call LoadData_Vat
   If Trim$(txtVatRate.Text) = "" Or Trim$(txtVatRate.Text) = "0" Then
      txtVatRate.Text = mF122_DocInfo.VAT_RATE
   End If
   
   mLock.UnlockUI
   With txtSuppilerCode
      If .Visible And .Enabled Then .SetFocus
   End With
   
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

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearScreen(True, True)
   Call ClearGrid
   
   iMode = Add
   dMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
     
   mLock.UnlockUI
   With txtF122No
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

Private Sub cmdCancelDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call FillDetail
   
   dMode = Ready
   Call SetDetailMode(dMode)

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

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      iMode = Initial
      
      Call ClearScreen(True, True)
      Call ClearDetail
      Call ClearGrid
   ElseIf iMode = Edit Then
      iMode = Ready
      
      Call ClearScreen(False, True)
      If Not LoadData Then GoTo BEFORE_EXIT
      If Not LoadData_F101 Then GoTo BEFORE_EXIT
      Call FillDetail
   End If
   
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   With txtF122No
      If .Visible And .Enabled Then .SetFocus
   End With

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

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   With mskDate(Index)
      If .Visible And .Enabled Then .SetFocus
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteDetail_Click()
   On Error GoTo ErrHandle
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.row)
   
   If MsgBox("ต้องการลบข้อมูลผู้เสนอราคาหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
      
   Call mCArray.Remove(iRow)
   Call ReorderSeq
   Call ClearDetail
      
   mCGridEx.Rebind
   
   dMode = Ready
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If MsgBox("ต้องการลบข้อมูลบันทึกบัญชีเปรียบเทียบราคา (พ.1-22) หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT

   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True, True)
   Call ClearGrid
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   With txtF122No
      If .Visible And .Enabled Then .SetFocus
   End With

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

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call DoShowDetail(True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   
   If Not Validate_Detail Then GoTo BEFORE_EXIT
   If Not UpdateData_Detail Then GoTo BEFORE_EXIT
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditPrice_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call DoShowDetail(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditPrice_Click")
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

   iMode = Edit
   dMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   With txtF122No
      If .Visible And .Enabled Then .SetFocus
   End With
   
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

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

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

Private Sub cmdFindSupplier_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCL005
   Set frm = New frmACCL005
   
   frm.Show vbModal, Me
   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
   
   txtSuppilerCode.id = frm.P_SUPPLIER_ID
   txtSuppilerCode.tag = frm.P_SUPPLIER_ID
   txtSuppilerCode.Text = frm.P_SUPPLIER_CODE
   txtSuppilerName.Text = frm.P_SUPPLIER_NAME
   
   mLock.UnlockUI
   With txtSuppilerCode
      If .Visible And .Enabled Then .SetFocus
   End With
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
            
   Call DoSearchF122

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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
   
   Dim mclsArray As clsReport
   Dim sCoh_no As String
   Dim erlngSout As Long

   '#############  Load Form Preview ################
   If Not frmPrintPreview Is Nothing Then Set frmPrintPreview = Nothing
   Set frmPrintPreview = New frmPreview
   
   Load frmPrintPreview
   Set mclsArray = New clsRptEMSFA20

   Set mclsArray.VSPrinter = frmPrintPreview.mSVSP

   Call mclsArray.AddParam(mF122_DocInfo.F122_ID, "F122_ID")
   Call mclsArray.AddParam(gUser.ORG_ID, "ORG_ID")
   Call mclsArray.AddParam(mProcureMethodDesc, "PROCURE_METHOD_DESC")

   '############# Preview Report ################
   If Not mclsArray.Previews(erlngSout) Then GoTo BEFORE_EXIT

   '############# Show Report ################
   Call Openform_Child(frmPrintPreview, frmMain.hwnd, True)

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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_Detail Then GoTo BEFORE_EXIT
   If Not InsertData_Detail Then GoTo BEFORE_EXIT
   
   Call ClearDetail
   
   cboVat.listindex = CBO_VAT.INC_VAT
   txtVatRate.Text = mF122_DocInfo.VAT_RATE
   
   mLock.UnlockUI
   With txtSuppilerCode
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

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   Dim sData As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not Validate_Master Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If

   If Not LoadData() Then GoTo BEFORE_EXIT
   Call FillDetail
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   With txtF122No
      If .Visible And .Enabled Then .SetFocus
   End With
      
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

Private Sub cmdFindF101_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSSA45
   Set frm = New frmEMSSA45
   
   frm.P_FLAG_FOR_F122 = True
   
   frm.Show vbModal, Me
   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
   
   mF122_DocInfo.F101_ID = frm.P_F101_ID
   If Not LoadData_F101 Then GoTo BEFORE_EXIT
   
   Call UpdateDetail_Count
   
   mLock.UnlockUI
   With txtF122No
      If .Visible And .Enabled Then .SetFocus
   End With
   
BEFORE_EXIT:
   Call Unload(frmEMSSA45)
   Set frmEMSSA45 = Nothing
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

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call DoSearchF122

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

Private Sub frmF122_Detail_UnloadForm()
On Error GoTo ErrHandle

   If Not frmF122_Detail.gNORMAL_EXIT Then GoTo BEFORE_EXIT
   
   Call ClearGrid
   If Not LoadData Then GoTo BEFORE_EXIT
   Call FillDetail
   
   'อยู่ในโหมดเดิม
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   With txtF122No
      If .Visible And .Enabled Then .SetFocus
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmF122_Detail_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmPrintPreview_UnloadForm()
On Error GoTo ErrHandle

   If Not frmPrintPreview Is Nothing Then Set frmPrintPreview = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmPrintPreview_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.row)

   If ColIndex = (GCOL.C_FLAG_QUALIFY_DISP + 1) Then
      If mCArray(iRow, GCOL.C_FLAG_QUALIFY_DISP) = CHECK_FALSE Then
         If MsgBox("ต้องการเลือกร้านค้า " & mCArray(iRow, GCOL.C_SUPPLIER_NAME) & " หรือไม่", _
            vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            Cancel = True
         Else
            Call ClearFlagQualify
            grdData.value(GCOL.C_FLAG_QUALIFY_DISP + 1) = CHECK_TRUE
            mCArray(iRow, GCOL.C_FLAG_QUALIFY_DISP) = CHECK_TRUE
            mCArray(iRow, GCOL.C_FLAG_QUALIFY) = FLAG_Y
         End If
      Else
         Call ClearFlagQualify
      End If
      mCGridEx.Rebind
      grdData.row = iRow
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_BeforeColEdit")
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

   Call FillDetail
   Call SetDetailMode(dMode)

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

Private Sub mskBid_Time_GotFocus()
   On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskBid_Time)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskBid_Time_GotFocus")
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

Private Sub txtF122No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True, False)
   Call ClearDetail
   Call ClearGrid
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF122No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF122No_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   Dim obj As control
   If Not mLock.lockUI Then
      Exit Sub
   End If
      
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If iMode = Initial Then
      mF122_DocInfo.F122_NO = Trim$(txtF122No.Text)
   End If
   
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If Not LoadData Then GoTo BEFORE_EXIT
   If Not LoadData_F101 Then GoTo BEFORE_EXIT
   Call FillDetail

   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   With txtF122No
     If .Visible And .Enabled Then .SetFocus
   End With
   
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

Private Sub txtSuppilerCode_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtSuppilerCode.id = ""
   txtSuppilerCode.tag = ""
   txtSuppilerName.Text = ""
   txtSuppilerAddress.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSuppilerCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSuppilerCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not Validate_SupplierNo Then GoTo BEFORE_EXIT

   If mF122_DocInfo.ORG_ID = "" Then
      mF122_DocInfo.ORG_ID = gUser.ORG_ID
   End If

   Set clsSupp = New clsSupplier

   If Not GetSupplier(mF122_DocInfo.ORG_ID, txtSuppilerCode, txtSuppilerName, clsSupp) Then GoTo BEFORE_EXIT
   
   txtSuppilerAddress.Text = clsSupp.P_ADDRESS

   mLock.UnlockUI
   With txtSuppilerCode
      If .Visible And .Enabled Then .SetFocus
   End With

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSuppilerNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

