VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS256 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7425
   ClientLeft      =   225
   ClientTop       =   810
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   7425
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdImportFile 
      Caption         =   "นำเข้าไฟล์"
      Height          =   375
      Left            =   5040
      TabIndex        =   46
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdCurrentRate 
      Caption         =   "แสดงอัตราล่าสุด"
      Height          =   375
      Left            =   7590
      TabIndex        =   45
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   41
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExportFile 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   6300
      TabIndex        =   11
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3780
      TabIndex        =   10
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9030
      TabIndex        =   13
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2520
      TabIndex        =   9
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1260
      TabIndex        =   8
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   6720
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   12
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   6420
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   600
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   5265
         TabIndex        =   42
         Top             =   600
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   4575
         Index           =   1
         Left            =   360
         TabIndex        =   35
         Top             =   1800
         Width           =   5985
         Begin VB.Frame Frame6 
            BackColor       =   &H00E8EFE0&
            Height          =   615
            Left            =   240
            TabIndex        =   37
            Top             =   3840
            Width           =   10455
            Begin VB.CommandButton cmdDetail2Del 
               Caption         =   "ลบรายการ"
               Height          =   300
               Left            =   8880
               TabIndex        =   40
               Top             =   200
               Width           =   1335
            End
            Begin VB.CommandButton cmdDetail2Edit 
               Caption         =   "แก้ไขรายการ"
               Height          =   300
               Left            =   7440
               TabIndex        =   39
               Top             =   200
               Width           =   1335
            End
            Begin VB.CommandButton cmdDetail2Add 
               Caption         =   "เพิ่มรายการ"
               Height          =   300
               Left            =   6000
               TabIndex        =   38
               Top             =   200
               Width           =   1335
            End
         End
         Begin GridEX20.GridEX GridEX2 
            Height          =   3585
            Left            =   240
            TabIndex        =   36
            Top             =   240
            Width           =   10455
            _ExtentX        =   18441
            _ExtentY        =   6324
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS256.frx":0000
            FormatStyle(2)  =   "frmEMSS256.frx":015C
            FormatStyle(3)  =   "frmEMSS256.frx":020C
            FormatStyle(4)  =   "frmEMSS256.frx":02C0
            FormatStyle(5)  =   "frmEMSS256.frx":0398
            FormatStyle(6)  =   "frmEMSS256.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS256.frx":0530
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   600
         Width           =   315
      End
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3960
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   180
         Width           =   315
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   4575
         Index           =   0
         Left            =   360
         TabIndex        =   26
         Top             =   1800
         Width           =   10995
         Begin VB.Frame Frame1 
            BackColor       =   &H00E8EFE0&
            Enabled         =   0   'False
            Height          =   615
            Index           =   0
            Left            =   240
            TabIndex        =   29
            Top             =   3840
            Width           =   10455
            Begin VB.CommandButton cmdDetailAdd 
               Caption         =   "เพิ่มรายการ"
               Enabled         =   0   'False
               Height          =   300
               Left            =   6000
               TabIndex        =   33
               Top             =   200
               Width           =   1335
            End
            Begin VB.CommandButton cmdDetailEdit 
               Caption         =   "แก้ไขรายการ"
               Height          =   300
               Left            =   7440
               TabIndex        =   32
               Top             =   200
               Width           =   1335
            End
            Begin VB.CommandButton cmdDetailDel 
               Caption         =   "ลบรายการ"
               Height          =   300
               Left            =   8880
               TabIndex        =   31
               Top             =   200
               Width           =   1335
            End
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   3585
            Left            =   240
            TabIndex        =   30
            Top             =   240
            Width           =   10455
            _ExtentX        =   18441
            _ExtentY        =   6324
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS256.frx":0708
            FormatStyle(2)  =   "frmEMSS256.frx":07E8
            FormatStyle(3)  =   "frmEMSS256.frx":0944
            FormatStyle(4)  =   "frmEMSS256.frx":09F4
            FormatStyle(5)  =   "frmEMSS256.frx":0AA8
            FormatStyle(6)  =   "frmEMSS256.frx":0B80
            FormatStyle(7)  =   "frmEMSS256.frx":0C38
            ImageCount      =   0
            PrinterProperties=   "frmEMSS256.frx":0C58
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6420
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   180
         Width           =   315
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   60
         TabIndex        =   15
         Top             =   6420
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   840
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   3900
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   6600
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   9600
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   5880
            TabIndex        =   23
            Top             =   0
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   22
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   3240
            TabIndex        =   21
            Top             =   0
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Index           =   0
            Left            =   300
            TabIndex        =   20
            Top             =   0
            Width           =   555
         End
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1740
         TabIndex        =   0
         Top             =   180
         Width           =   2190
         _ExtentX        =   3863
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
         Left            =   5265
         TabIndex        =   2
         Top             =   180
         Width           =   1095
         _ExtentX        =   1931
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
         Left            =   1740
         TabIndex        =   4
         Top             =   600
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1740
         TabIndex        =   6
         Top             =   1000
         Width           =   7905
         _ExtentX        =   13944
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS_Control.SmartTab stbMenuBudgetYear 
         Height          =   495
         Left            =   360
         TabIndex        =   34
         Top             =   1440
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   873
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Label lblExpDate 
         BackColor       =   &H80000004&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สิ้นสุด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4470
         TabIndex        =   43
         Top             =   600
         Width           =   735
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   315
         TabIndex        =   28
         Top             =   1000
         Width           =   1305
      End
      Begin VB.Label lblEffDate 
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เริ่มใช้"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   2
         Left            =   840
         TabIndex        =   27
         Top             =   600
         Width           =   825
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   330
         TabIndex        =   25
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label lblDocDate 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   1
         Left            =   4680
         TabIndex        =   24
         Top             =   240
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmEMSS256"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS256"
Private Const SCREEN_ID = "EMSS256"
Private Const TITLE_NAME = "บัญชีอัตราค่าเช่าตามกลุ่มเครื่องจักรกล ยี่ห้อ รุ่น และปีที่ผลิต"
Private iMode As Enum_ScrMode
Private mArray As CgrdArray
Private mGridEX As CGridEX
Private mArray2 As CgrdArray
Private mArray3 As CgrdArray
Private mGridEX2 As CGridEX
Private InsRateEquipModel As Boolean
Private modeButtonGroupDetail As Boolean

Private mColumnName() As String
Private mFlagCheckRateAmt As Boolean

Private mTmpEffDateForCheck As String
Private mServiceOption As String

Private mFlagCheck As Boolean
Private mFlagAddDataInGrid As Boolean ' เช็คสำหรับเพิ่มข้อมูลต่อๆกันใน GridEx1
Private mFlagAddDataInGrid2 As Boolean ' เช็คสำหรับเพิ่มข้อมูลต่อๆกันใน GridEx2
Private mFlagKeyOnly As Boolean

Private mTmpDocNo As String
Private mTmpDocDate As String
Private mTmpEffDate As String
Private mTmpRemark As String

Private mDateFrom As String
Private mDateTo As String
Private mTmpPathName As String
Private mFlagCurrent As String

Private mDateFromForLast As String
Private mDateToForLast As String
Private mSrhFlagForLast As String
Private mToFile As String

Private mFlagInsertDataGroup2 As Boolean

Private mArrayForUpdate As CgrdArray 'สำหรับส่งชุด Data ไป Update อีกหน้า
Private mRowDataInGridForUpdate() As String ' เก็บบรรทัดของ Record ที่นำไป Update

'Private mFlagBindGrid As Boolean 'ใช้เช็คตอนสร้าง Grid
Private modeIns As Boolean
Private modeDel As Boolean
Private modeSearch As Boolean
Private mFlagButtonCancel As Boolean

Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private screenMode As TypeMode
Private screenModeDetail As TypeMode

Private mRate_id As String
Private mEqTypeCode As String
Private mEqMakeCode As String
Private mEqMakeName As String
Private mEqModelCode As String
Private mEqModelName As String
Private mEqYyyy As String
Private mRentGroupCodeFrom As String
Private mRentGroupCodeTo As String
Private mRateDohFlag As String     ' I = ในกรม, O = นอกกรม
Private mSYS_DATE As String

Private Const CONST_RATE_DOH_FLAG_I = "I"      'ในกรม
Private Const CONST_RATE_DOH_FLAG_O = "O"     'นอกกรม
Private Const CONST_IMPORT_RATE_DOH_FLAG_I = "ใน"
Private Const CONST_IMPORT_RATE_DOH_FLAG_O = "นอก"
Private Const CONST_I_NAME = "อัตราค่าเช่ากรมทางหลวง"
Private Const CONST_O_NAME = "อัตราค่าเช่านอกกรมทางหลวง"

Private Const CONST_SRH_FLAG_C = "C" ' ช่วงเวลาปัจจุบัน
Private Const CONST_SRH_FLAG_B = "B" ' ช่วงเวลาตั้งแต่ - ถึง
Private Const CONST_SRH_FLAG_L = "L"  ' อัตราล่าสุด

' *********************** For Grid ************************
Private Const CONST_COL_COUNT = 36
Private Const CONST_CODE = 0 'รหัส-กลุ่มเครื่องจักร
Private Const CONST_NAME = 1 'ยี่ห้อเครื่องจักรกล
Private Const CONST_EQ_MODEL_NAME = 2 'รุ่น
Private Const CONST_EQ_YYYY = 3 'ปี
Private Const CONST_RENT_GROUP_NAME = 4 'ชื่อกลุ่ม
Private Const CONST_RENT_TYPE_NAME = 5 'ประเภทค่าเช่า
Private Const CONST_MONTH_RATE_STEP = 6 'ขั้นอัตราค่าเช่า (เดือน)
Private Const CONST_DETAIL = 7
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
Private Const CONST_TMP_EQ_TYPE_CODE = 28
Private Const CONST_TMP_RENT_GROUP_CODE = 29
Private Const CONST_TMP_RENT_TYPE_CODE = 30
Private Const CONST_TMP_RATE_D_ID = 31
Private Const CONST_TMP_EQ_MAKE_CODE = 32
Private Const CONST_TMP_EQ_MAKE_NAME = 33
Private Const CONST_TMP_EQ_MODEL_CODE = 34
Private Const CONST_TMP_EQ_YYYY = 35


' *********************** For Service ************************
Private Const CONST_SER_COL_COUNT = 31
Private Const CONST_SER_RENT_GROUP_CODE = 0
Private Const CONST_SER_RENT_GROUP_NAME = 1
Private Const CONST_SER_RENT_TYPE_CODE = 2
Private Const CONST_SER_RENT_TYPE_NAME = 3
Private Const CONST_SER_EQ_TYPE_CODE = 4
Private Const CONST_SER_MONTH_RATE_STEP = 5
Private Const CONST_SER_EQ_MAKE_CODE = 6
Private Const CONST_SER_EQ_MAKE_NAME = 7
Private Const CONST_SER_EQ_MODEL_CODE = 8
Private Const CONST_SER_EQ_MODEL_NAME = 9
Private Const CONST_SER_EQ_YYYY = 10
Private Const CONST_SER_RATE01_AMT = 11
Private Const CONST_SER_RATE02_AMT = 12
Private Const CONST_SER_RATE03_AMT = 13
Private Const CONST_SER_RATE04_AMT = 14
Private Const CONST_SER_RATE05_AMT = 15
Private Const CONST_SER_RATE06_AMT = 16
Private Const CONST_SER_RATE07_AMT = 17
Private Const CONST_SER_RATE08_AMT = 18
Private Const CONST_SER_RATE09_AMT = 19
Private Const CONST_SER_RATE10_AMT = 20
Private Const CONST_SER_RATE11_AMT = 21
Private Const CONST_SER_RATE12_AMT = 22
Private Const CONST_SER_RATE13_AMT = 23
Private Const CONST_SER_RATE14_AMT = 24
Private Const CONST_SER_RATE15_AMT = 25
Private Const CONST_SER_RATE16_AMT = 26
Private Const CONST_SER_RATE17_AMT = 27
Private Const CONST_SER_RATE18_AMT = 28
Private Const CONST_SER_RATE19_AMT = 29
Private Const CONST_SER_RATE20_AMT = 30

' *********************** For Get Last Rate ************************
Private Const CONST_LAST_COL_COUNT = 33
Private Const CONST_LAST_RATE_D_ID = 0
Private Const CONST_LAST_RATE_DOH_FLAG = 1
Private Const CONST_LAST_EQ_TYPE_CODE = 2
Private Const CONST_LAST_RENT_TYPE_CODE = 3
Private Const CONST_LAST_RENT_GROUP_CODE = 4
Private Const CONST_LAST_EQ_MAKE_CODE = 5
Private Const CONST_LAST_EQ_MODEL_CODE = 6
Private Const CONST_LAST_EQ_YYYY = 7
Private Const CONST_LAST_RENT_GROUP_NAME = 8
Private Const CONST_LAST_EQ_MAKE_NAME = 9
Private Const CONST_LAST_EQ_MODEL_NAME = 10
Private Const CONST_LAST_RENT_TYPE_NAME = 11
Private Const CONST_LAST_RATE01_AMT = 12
Private Const CONST_LAST_RATE02_AMT = 13
Private Const CONST_LAST_RATE03_AMT = 14
Private Const CONST_LAST_RATE04_AMT = 15
Private Const CONST_LAST_RATE05_AMT = 16
Private Const CONST_LAST_RATE06_AMT = 17
Private Const CONST_LAST_RATE07_AMT = 18
Private Const CONST_LAST_RATE08_AMT = 19
Private Const CONST_LAST_RATE09_AMT = 20
Private Const CONST_LAST_RATE10_AMT = 21
Private Const CONST_LAST_RATE11_AMT = 22
Private Const CONST_LAST_RATE12_AMT = 23
Private Const CONST_LAST_RATE13_AMT = 24
Private Const CONST_LAST_RATE14_AMT = 25
Private Const CONST_LAST_RATE15_AMT = 26
Private Const CONST_LAST_RATE16_AMT = 27
Private Const CONST_LAST_RATE17_AMT = 28
Private Const CONST_LAST_RATE18_AMT = 29
Private Const CONST_LAST_RATE19_AMT = 30
Private Const CONST_LAST_RATE20_AMT = 31
Private Const CONST_LAST_MONTH_RATE_STEP = 32

Private Enum COL_IMPORT_HEADER
   HEADER_BOOKMARK
   HEADER_DOC_NO
   HEADER_DOC_DATE
   HEADER_EFF_DATE
   HEADER_EXP_DATE
   HEADER_REMARK
   count
End Enum

Private Enum COL_IMPORT_DETAIL
   DETAIL_BOOKMARK
   RATE_DOH_FLAG
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   EQ_MAKE_CODE
   EQ_MODEL_CODE
   EQ_YYYY
   RENT_TYPE_NAME
   RATE01_AMT
   RATE02_AMT
   RATE03_AMT
   RATE04_AMT
   RATE05_AMT
   RATE06_AMT
   RATE07_AMT
   RATE08_AMT
   RATE09_AMT
   RATE10_AMT
   RATE11_AMT
   RATE12_AMT
   RATE13_AMT
   RATE14_AMT
   RATE15_AMT
   RATE16_AMT
   RATE17_AMT
   RATE18_AMT
   RATE19_AMT
   RATE20_AMT
   count
End Enum

Private mEQ_MAKE_CODE_OLD As String
Private mEQ_MAKE_NAME_OLD As String
Private mRENT_GROUP_CODE_OLD As String
Private mRENT_GROUP_NAME_OLD As String
Private mRENT_JOB_CODE_OLD As String
Private mRENT_JOB_NAME_OLD As String
Private mRENT_TYPE_CODE_OLD As String
Private mRENT_TYPE_NAME_OLD As String

Private Const MENU_NAME_0 = "อัตรากรมทางหลวง"
Private Const MENU_NAME_1 = "อัตรานอกกรมทางหลวง"

Private Const DOC_NO_LABEL = "เลขที่หนังสืออนุมัติ"
Private Const DOC_DATE_LABEL = "ลงวันที่หนังสือ"
Private Const EFF_DATE_LABEL = "วันที่เริ่มใช้"
Private Const REMARK_LABEL = "หมายเหตุ"

Private mRateID As String
Private mDocNo As String
Private mDocNoOld As String
Private mDocDate As String
Private mEffDate As String
Private mExpDate As String
Private mRemark As String
Private mRateRentGroupName As String
'Private mEqMakeCode As String
Private mRentGroupCode As String
'Private mRateDohFlag As String
Private bFromLoad As Boolean

Public Property Get gRATE_ID() As String
   gRATE_ID = mRateID
End Property
Public Property Get gDOC_NO() As String
   gDOC_NO = mDocNo
End Property
Public Property Get gDOC_DATE() As String
   gDOC_DATE = mDocDate
End Property
Public Property Get gEFF_DATE() As String
   gEFF_DATE = mEffDate
End Property
Public Property Get gEXP_DATE() As String
   gEXP_DATE = mExpDate
End Property
Public Property Get gREMARK() As String
   gREMARK = mRemark
End Property
Public Property Get gRATE_RENT_GROUP_NAME() As String
   gRATE_RENT_GROUP_NAME = mRateRentGroupName
End Property
Public Property Get gEQ_MAKE_CODE() As String
   gEQ_MAKE_CODE = mEqMakeCode
End Property
Public Property Get gRENT_GROUP_CODE() As String
   gRENT_GROUP_CODE = mRentGroupCode
End Property
Public Property Get gRATE_DOH_FLAG() As String
   gRATE_DOH_FLAG = mRateDohFlag
End Property




Private Sub cmdCurrentRate_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   mSrhFlagForLast = CONST_SRH_FLAG_L
   If GetLastRateEquipModel Then
      screenModeDetail.Mode = Ready
      Call manageObjectDetail(screenModeDetail.Mode)
      Call manageObjectDetail2(screenModeDetail.Mode)
      cmdCurrentRate.Visible = False
   End If
   'End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCurrentRate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function myCurrentRate() As Boolean
On Error GoTo ErrHandle
   Dim pTmpFromDate As String
   Dim pTmpToDate As String
   Dim pTmpSrhFlag As String
   Dim frm As frmEMSS232_2

   myCurrentRate = False
   Set frm = New frmEMSS232_2
   Load frm
   frm.show vbModal
   
   If Not frm.IsInSide Then
      pTmpFromDate = frm.gFROM_DATE
      pTmpToDate = frm.gTO_DATE
      pTmpSrhFlag = frm.gSRH_FLAG
      mToFile = frm.gTO_FILE
      mDateFromForLast = DateDMY2YMD(pTmpFromDate)
      mDateToForLast = DateDMY2YMD(pTmpToDate)
      mSrhFlagForLast = pTmpSrhFlag
      myCurrentRate = True
   End If
   
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "myCurrentRate")
   Err.Raise gErrhandler.LastErrNo, "myCurrentRate", gErrhandler.LastErrMsg
End Function


Private Function GetLastRateEquipModel() As Boolean
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData() As String
   Dim sDOC_NO As String, sDoc_no_like As String
   Dim sDOH_ID As String
   Dim sDateFrom As String
   Dim sDateTo As String
   Dim sFormat As String
   Dim pDataReturn() As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim RowCount As Long

   Dim pRateDID As String
   Dim pRateDohFlag As String
   Dim pRentTypeCode As String
   Dim pEqtypeCode As String
   Dim pRentGroupCode As String
   Dim pRentGroupName As String
   Dim pRentTypeName As String
   Dim pEqMakeCode As String
   Dim pEqMakeName As String
   Dim pEqModelCode As String
   Dim pEqModelName As String
   Dim pEqYyyy As String
   
   Dim pTmpRate01 As String
   Dim pTmpRate02 As String
   Dim pTmpRate03 As String
   Dim pTmpRate04 As String
   Dim pTmpRate05 As String
   Dim pTmpRate06 As String
   Dim pTmpRate07 As String
   Dim pTmpRate08 As String
   Dim pTmpRate09 As String
   Dim pTmpRate10 As String
   Dim pTmpRate11 As String
   Dim pTmpRate12 As String
   Dim pTmpRate13 As String
   Dim pTmpRate14 As String
   Dim pTmpRate15 As String
   Dim pTmpRate16 As String
   Dim pTmpRate17 As String
   Dim pTmpRate18 As String
   Dim pTmpRate19 As String
   Dim pTmpRate20 As String
   Dim pMonthRateStep As String

   Dim pTmpRateDohFlag As String
   Dim pTmpEqTypeCode As String
   Dim pTmpRentGroupCode As String
   Dim pTmpEqMakeCode As String
   Dim pTmpEqModelCode As String
   Dim pTmpEqYyyy As String

   Dim pEqTypeCodeOld As String
   Dim pRentGroupCodeOld As String
   Dim cls As clsPipeData
   Dim sTmp1 As String
   Dim sTmp2 As String
   Dim sCheckStatus As Boolean
   Dim i As Long

   sTmp1 = ""
   sTmp2 = ""
   sCheckStatus = False

   GetLastRateEquipModel = False

   'If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
   mArray.Clear
   'Else
   mArray2.Clear
   'End If

   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "SRH_FLAG", mSrhFlagForLast) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", gCurrentDate) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_GetFromLastRateEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "อัตราล่าสุด") Then
      mArray.Clear
      mGridEX.Rebind
      mArray2.Clear
      mGridEX2.Rebind
      GoTo BEFORE_EXIT
   End If

   'Output Data
   RowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

    If RowCount < 1 Then GoTo BEFORE_EXIT

   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_LAST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_LAST_RATE_D_ID, "RATE_D_ID")
   Call cls.SetValue(CONST_LAST_RATE_DOH_FLAG, "RATE_DOH_FLAG")
   Call cls.SetValue(CONST_LAST_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_LAST_RENT_TYPE_CODE, "RENT_TYPE_CODE")
   Call cls.SetValue(CONST_LAST_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_LAST_EQ_MAKE_CODE, "EQ_MAKE_CODE")
   Call cls.SetValue(CONST_LAST_EQ_MODEL_CODE, "EQ_MODEL_CODE")
   Call cls.SetValue(CONST_LAST_EQ_YYYY, "EQ_YYYY")
   Call cls.SetValue(CONST_LAST_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(CONST_LAST_EQ_MAKE_NAME, "EQ_MAKE_NAME")
   Call cls.SetValue(CONST_LAST_EQ_MODEL_NAME, "EQ_MODEL_NAME")
   Call cls.SetValue(CONST_LAST_RENT_TYPE_NAME, "RENT_TYPE_NAME")
   
   Call cls.SetValue(CONST_LAST_RATE01_AMT, "RATE01_AMT")
   Call cls.SetValue(CONST_LAST_RATE02_AMT, "RATE02_AMT")
   Call cls.SetValue(CONST_LAST_RATE03_AMT, "RATE03_AMT")
   Call cls.SetValue(CONST_LAST_RATE04_AMT, "RATE04_AMT")
   Call cls.SetValue(CONST_LAST_RATE05_AMT, "RATE05_AMT")
   Call cls.SetValue(CONST_LAST_RATE06_AMT, "RATE06_AMT")
   Call cls.SetValue(CONST_LAST_RATE07_AMT, "RATE07_AMT")
   Call cls.SetValue(CONST_LAST_RATE08_AMT, "RATE08_AMT")
   Call cls.SetValue(CONST_LAST_RATE09_AMT, "RATE09_AMT")
   Call cls.SetValue(CONST_LAST_RATE10_AMT, "RATE10_AMT")
   Call cls.SetValue(CONST_LAST_RATE11_AMT, "RATE11_AMT")
   Call cls.SetValue(CONST_LAST_RATE12_AMT, "RATE12_AMT")
   Call cls.SetValue(CONST_LAST_RATE13_AMT, "RATE13_AMT")
   Call cls.SetValue(CONST_LAST_RATE14_AMT, "RATE14_AMT")
   Call cls.SetValue(CONST_LAST_RATE15_AMT, "RATE15_AMT")
   Call cls.SetValue(CONST_LAST_RATE16_AMT, "RATE16_AMT")
   Call cls.SetValue(CONST_LAST_RATE17_AMT, "RATE17_AMT")
   Call cls.SetValue(CONST_LAST_RATE18_AMT, "RATE18_AMT")
   Call cls.SetValue(CONST_LAST_RATE19_AMT, "RATE19_AMT")
   Call cls.SetValue(CONST_LAST_RATE20_AMT, "RATE20_AMT")
   Call cls.SetValue(CONST_LAST_MONTH_RATE_STEP, "MONTH_RATE_STEP")
   
   For i = 0 To RowCount - 1
      pRateDohFlag = cls.GetValue(CONST_LAST_RATE_DOH_FLAG)
      pEqMakeCode = cls.GetValue(CONST_LAST_EQ_MAKE_CODE)
      pEqMakeName = cls.GetValue(CONST_LAST_EQ_MAKE_NAME)
      pEqModelCode = cls.GetValue(CONST_LAST_EQ_MODEL_CODE)
      pEqModelName = cls.GetValue(CONST_LAST_EQ_MODEL_NAME)
      pEqYyyy = cls.GetValue(CONST_LAST_EQ_YYYY)
      pRentGroupCode = cls.GetValue(CONST_LAST_RENT_GROUP_CODE)
      pEqtypeCode = cls.GetValue(CONST_LAST_EQ_TYPE_CODE)

      pData(CONST_RENT_GROUP_NAME) = cls.GetValue(CONST_LAST_RENT_GROUP_NAME)
      If pRateDohFlag <> pTmpRateDohFlag Or pEqtypeCode <> pTmpEqTypeCode Or pRentGroupCode <> pTmpRentGroupCode Or pEqModelCode <> pTmpEqModelCode Or pEqYyyy <> pTmpEqYyyy Then
         pData(CONST_CODE) = pEqtypeCode & "-" & pRentGroupCode
         'pData(CONST_NAME) = cls.GetValue(CONST_LAST_RENT_GROUP_NAME)
         pData(CONST_NAME) = pEqMakeName
         pData(CONST_EQ_MODEL_NAME) = pEqModelName
         pData(CONST_EQ_YYYY) = pEqYyyy
         
         pTmpRateDohFlag = pRateDohFlag
         pTmpEqTypeCode = pEqtypeCode
         pTmpRentGroupCode = pRentGroupCode
         pTmpEqModelCode = pEqModelCode
         pTmpEqYyyy = pEqYyyy
      Else
         pData(CONST_CODE) = ""
         pData(CONST_NAME) = ""
         pData(CONST_EQ_MODEL_NAME) = ""
         pData(CONST_EQ_YYYY) = ""
         pData(CONST_RENT_GROUP_NAME) = ""
      End If
      
      
      pData(CONST_RENT_TYPE_NAME) = cls.GetValue(CONST_LAST_RENT_TYPE_NAME)
      pData(CONST_MONTH_RATE_STEP) = cls.GetValue(CONST_LAST_MONTH_RATE_STEP)
      
      
      
      pTmpRate01 = cls.GetValue(CONST_LAST_RATE01_AMT)
      If pTmpRate01 = "0" Then
         pTmpRate01 = ""
      End If
      pData(CONST_RATE01_AMT) = pTmpRate01
      
      pTmpRate02 = cls.GetValue(CONST_LAST_RATE02_AMT)
      If pTmpRate02 = "0" Then
         pTmpRate02 = ""
      End If
      pData(CONST_RATE02_AMT) = pTmpRate02
      
      pTmpRate03 = cls.GetValue(CONST_LAST_RATE03_AMT)
      If pTmpRate03 = "0" Then
         pTmpRate03 = ""
      End If
      pData(CONST_RATE03_AMT) = pTmpRate03
      
      pTmpRate04 = cls.GetValue(CONST_LAST_RATE04_AMT)
      If pTmpRate04 = "0" Then
         pTmpRate04 = ""
      End If
      pData(CONST_RATE04_AMT) = pTmpRate04
      
      pTmpRate05 = cls.GetValue(CONST_LAST_RATE05_AMT)
      If pTmpRate05 = "0" Then
         pTmpRate05 = ""
      End If
      pData(CONST_RATE05_AMT) = pTmpRate05
      
      pTmpRate06 = cls.GetValue(CONST_LAST_RATE06_AMT)
      If pTmpRate06 = "0" Then
         pTmpRate06 = ""
      End If
      pData(CONST_RATE06_AMT) = pTmpRate06
      
      pTmpRate07 = cls.GetValue(CONST_LAST_RATE07_AMT)
      If pTmpRate07 = "0" Then
         pTmpRate07 = ""
      End If
      pData(CONST_RATE07_AMT) = pTmpRate07
      
      pTmpRate08 = cls.GetValue(CONST_LAST_RATE08_AMT)
      If pTmpRate08 = "0" Then
         pTmpRate08 = ""
      End If
      pData(CONST_RATE08_AMT) = pTmpRate08
      
      pTmpRate09 = cls.GetValue(CONST_LAST_RATE09_AMT)
      If pTmpRate09 = "0" Then
         pTmpRate09 = ""
      End If
      pData(CONST_RATE09_AMT) = pTmpRate09
      
      pTmpRate10 = cls.GetValue(CONST_LAST_RATE10_AMT)
      If pTmpRate10 = "0" Then
         pTmpRate10 = ""
      End If
      pData(CONST_RATE10_AMT) = pTmpRate10
      
      pTmpRate11 = cls.GetValue(CONST_LAST_RATE11_AMT)
      If pTmpRate11 = "0" Then
         pTmpRate11 = ""
      End If
      pData(CONST_RATE11_AMT) = pTmpRate11
      
      pTmpRate12 = cls.GetValue(CONST_LAST_RATE12_AMT)
      If pTmpRate12 = "0" Then
         pTmpRate12 = ""
      End If
      pData(CONST_RATE12_AMT) = pTmpRate12
      
      pTmpRate13 = cls.GetValue(CONST_LAST_RATE13_AMT)
      If pTmpRate13 = "0" Then
         pTmpRate13 = ""
      End If
      pData(CONST_RATE13_AMT) = pTmpRate13
      
      pTmpRate14 = cls.GetValue(CONST_LAST_RATE14_AMT)
      If pTmpRate14 = "0" Then
         pTmpRate14 = ""
      End If
      pData(CONST_RATE14_AMT) = pTmpRate14
      
      pTmpRate15 = cls.GetValue(CONST_LAST_RATE15_AMT)
      If pTmpRate15 = "0" Then
         pTmpRate15 = ""
      End If
      pData(CONST_RATE15_AMT) = pTmpRate15
      
      pTmpRate16 = cls.GetValue(CONST_LAST_RATE16_AMT)
      If pTmpRate16 = "0" Then
         pTmpRate16 = ""
      End If
      pData(CONST_RATE16_AMT) = pTmpRate16
      
      pTmpRate17 = cls.GetValue(CONST_LAST_RATE17_AMT)
      If pTmpRate17 = "0" Then
         pTmpRate17 = ""
      End If
      pData(CONST_RATE17_AMT) = pTmpRate17
      
      pTmpRate18 = cls.GetValue(CONST_LAST_RATE18_AMT)
      If pTmpRate18 = "0" Then
         pTmpRate18 = ""
      End If
      pData(CONST_RATE18_AMT) = pTmpRate18
      
      pTmpRate19 = cls.GetValue(CONST_LAST_RATE19_AMT)
      If pTmpRate19 = "0" Then
         pTmpRate19 = ""
      End If
      pData(CONST_RATE19_AMT) = pTmpRate19
      
      pTmpRate20 = cls.GetValue(CONST_LAST_RATE20_AMT)
      If pTmpRate20 = "0" Then
         pTmpRate20 = ""
      End If
      pData(CONST_RATE20_AMT) = pTmpRate20
      
      
      If pData(CONST_RATE01_AMT) = "" Then
         pData(CONST_DETAIL) = "ยังไม่มี"
      Else
         pData(CONST_DETAIL) = ""
      End If
      
      pData(CONST_TMP_EQ_TYPE_CODE) = pEqtypeCode
      pData(CONST_TMP_RENT_GROUP_CODE) = pRentGroupCode
      pData(CONST_TMP_RENT_TYPE_CODE) = cls.GetValue(CONST_LAST_RENT_TYPE_CODE)
      pData(CONST_TMP_EQ_MAKE_CODE) = pEqMakeCode
      pData(CONST_TMP_EQ_MAKE_NAME) = pEqMakeName
      pData(CONST_TMP_EQ_MODEL_CODE) = pEqModelCode
      pData(CONST_TMP_EQ_YYYY) = pEqYyyy
      
      If pRateDohFlag = CONST_RATE_DOH_FLAG_I Then
         mArray.Add pData
         If mFlagAddDataInGrid Then
            mFlagAddDataInGrid = False
         End If
         'sCheckStatus = True
      ElseIf pRateDohFlag = CONST_RATE_DOH_FLAG_O Then
         mArray2.Add pData
         If mFlagAddDataInGrid2 Then
            mFlagAddDataInGrid2 = False
         End If
         'sCheckStatus = True
      End If
      
      
   Next i
   
   mGridEX.Rebind
   mGridEX2.Rebind
   GetLastRateEquipModel = True
   modeSearch = False
   
'   If modeSearch Then
'      mGridEX.Rebind
'      mGridEX2.Rebind
'      GetLastRateRentGroup = True
'      modeSearch = False
'   Else
'      'If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'      mGridEX.Rebind
'      'Else
'      mGridEX2.Rebind
'      'End If
'      GetLastRateRentGroup = True
'   End If


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastRateEquipModel")
   Err.Raise gErrhandler.LastErrNo, "GetLastRateEquipModel", gErrhandler.LastErrMsg
End Function


Private Function GetForExportFile() As Boolean
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData() As String
   Dim sDOC_NO As String, sDoc_no_like As String
   Dim sDOH_ID As String
   Dim sDateFrom As String
   Dim sDateTo As String
   Dim sFormat As String
   Dim pDataReturn() As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim RowCount As Long
   
   Dim pDocNo As String
   Dim pDocDate As String
   Dim pEffDate As String
   Dim pExpDate As String

   Dim pRateDID As String
   Dim pRateDohFlag As String
   Dim pRentTypeCode As String
   Dim pEqtypeCode As String
   Dim pRentGroupCode As String
   Dim pRentGroupName As String
   Dim pRentTypeName As String
   Dim pEqMakeCode As String
   Dim pEqMakeName As String
   Dim pEqModelCode As String
   Dim pEqModelName As String
   Dim pEqYyyy As String
   
   Dim pTmpRate01 As String
   Dim pTmpRate02 As String
   Dim pTmpRate03 As String
   Dim pTmpRate04 As String
   Dim pTmpRate05 As String
   Dim pTmpRate06 As String
   Dim pTmpRate07 As String
   Dim pTmpRate08 As String
   Dim pTmpRate09 As String
   Dim pTmpRate10 As String
   Dim pTmpRate11 As String
   Dim pTmpRate12 As String
   Dim pTmpRate13 As String
   Dim pTmpRate14 As String
   Dim pTmpRate15 As String
   Dim pTmpRate16 As String
   Dim pTmpRate17 As String
   Dim pTmpRate18 As String
   Dim pTmpRate19 As String
   Dim pTmpRate20 As String
   Dim pMonthRateStep As String

   Dim pTmpEqTypeCode As String
   Dim pTmpRentGroupCode As String
   Dim pTmpEqMakeCode As String
   Dim pTmpEqModelCode As String
   Dim pTmpEqYyyy As String

   Dim pEqTypeCodeOld As String
   Dim pRentGroupCodeOld As String
   Dim cls As clsPipeData
   Dim sTmp1 As String
   Dim sTmp2 As String
   Dim pServiceName As String
   Dim sCheckStatus As Boolean
   Dim i As Long

   sTmp1 = ""
   sTmp2 = ""
   sCheckStatus = False

   GetForExportFile = False

   mArray3.Clear

   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "SRH_FLAG", mSrhFlagForLast) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", mDateFromForLast) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "TO_DATE", mDateToForLast) Then
      GoTo BEFORE_EXIT
   End If
   
   
   If mSrhFlagForLast = CONST_SRH_FLAG_C Then
      pServiceName = "E2_GetCurEquipModel"
   ElseIf mSrhFlagForLast = CONST_SRH_FLAG_B Then
      pServiceName = "E2_GetFromLastRateEquipModel"
   Else 'CONST_SRH_FLAG_L
      pServiceName = "E2_GetFromLastRateEquipModel"
   End If

   ' *** Call Service ***
   If Not CallService(gSASc, pServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   ' *** Check data ***
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "อัตราล่าสุด") Then
      mArray3.Clear
      GoTo BEFORE_EXIT
   End If

   'Output Data
   RowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT + 1) As String

    If RowCount < 1 Then GoTo BEFORE_EXIT

   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, 36, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(0, "DOC_NO")
   Call cls.SetValue(1, "DOC_DATE")
   Call cls.SetValue(2, "EFF_DATE")
   Call cls.SetValue(3, "EXP_DATE")
   Call cls.SetValue(4, "RATE_DOH_FLAG")
   Call cls.SetValue(5, "EQ_TYPE_CODE")
   Call cls.SetValue(6, "RENT_GROUP_CODE")
   Call cls.SetValue(7, "RENT_GROUP_NAME")
   Call cls.SetValue(8, "EQ_MAKE_CODE")
   Call cls.SetValue(9, "EQ_MAKE_NAME")
   Call cls.SetValue(10, "EQ_MODEL_CODE")
   Call cls.SetValue(11, "EQ_MODEL_NAME")
   Call cls.SetValue(12, "EQ_YYYY")
   Call cls.SetValue(13, "RENT_TYPE_CODE")
   Call cls.SetValue(14, "RENT_TYPE_NAME")
   Call cls.SetValue(15, "MONTH_RATE_STEP")
   
   Call cls.SetValue(16, "RATE01_AMT")
   Call cls.SetValue(17, "RATE02_AMT")
   Call cls.SetValue(18, "RATE03_AMT")
   Call cls.SetValue(19, "RATE04_AMT")
   Call cls.SetValue(20, "RATE05_AMT")
   Call cls.SetValue(21, "RATE06_AMT")
   Call cls.SetValue(22, "RATE07_AMT")
   Call cls.SetValue(23, "RATE08_AMT")
   Call cls.SetValue(24, "RATE09_AMT")
   Call cls.SetValue(25, "RATE10_AMT")
   Call cls.SetValue(26, "RATE11_AMT")
   Call cls.SetValue(27, "RATE12_AMT")
   Call cls.SetValue(28, "RATE13_AMT")
   Call cls.SetValue(29, "RATE14_AMT")
   Call cls.SetValue(30, "RATE15_AMT")
   Call cls.SetValue(31, "RATE16_AMT")
   Call cls.SetValue(32, "RATE17_AMT")
   Call cls.SetValue(33, "RATE18_AMT")
   Call cls.SetValue(34, "RATE19_AMT")
   Call cls.SetValue(35, "RATE20_AMT")
   
   For i = 0 To RowCount - 1
      pDocNo = cls.GetValue(0)
      pDocDate = cls.GetValue(1)
      pEffDate = cls.GetValue(2)
      pExpDate = cls.GetValue(3)
      pRateDohFlag = cls.GetValue(4)
      pEqtypeCode = cls.GetValue(5)
      pRentGroupCode = cls.GetValue(6)
      pRentGroupName = cls.GetValue(7)
      pEqMakeCode = cls.GetValue(8)
      pEqMakeName = cls.GetValue(9)
      pEqModelCode = cls.GetValue(10)
      pEqModelName = cls.GetValue(11)
      pEqYyyy = cls.GetValue(12)
      pRentTypeCode = cls.GetValue(13)
      pRentTypeName = cls.GetValue(14)
      pMonthRateStep = cls.GetValue(15)
      
      pData(0) = pDocNo
      pData(1) = ThaiDate(pDocDate, True)
      pData(2) = ThaiDate(pEffDate, True)
      pData(3) = ThaiDate(pExpDate, True)
      If pRateDohFlag = CONST_RATE_DOH_FLAG_I Then
         pRateDohFlag = CONST_IMPORT_RATE_DOH_FLAG_I
      Else
         pRateDohFlag = CONST_IMPORT_RATE_DOH_FLAG_O
      End If
      pData(4) = pRateDohFlag
      pData(5) = pEqtypeCode
      pData(6) = pRentGroupCode
      pData(7) = pEqMakeName
      pData(8) = pEqModelName
      pData(9) = pEqYyyy
      pData(10) = pRentGroupName
      pData(11) = pRentTypeName
      pData(12) = pMonthRateStep

      pTmpRate01 = cls.GetValue(16)
      If pTmpRate01 = "0" Then
         pTmpRate01 = ""
      End If
      pData(13) = pTmpRate01

      pTmpRate02 = cls.GetValue(17)
      If pTmpRate02 = "0" Then
         pTmpRate02 = ""
      End If
      pData(14) = pTmpRate02

      pTmpRate03 = cls.GetValue(18)
      If pTmpRate03 = "0" Then
         pTmpRate03 = ""
      End If
      pData(15) = pTmpRate03

      pTmpRate04 = cls.GetValue(19)
      If pTmpRate04 = "0" Then
         pTmpRate04 = ""
      End If
      pData(16) = pTmpRate04

      pTmpRate05 = cls.GetValue(20)
      If pTmpRate05 = "0" Then
         pTmpRate05 = ""
      End If
      pData(17) = pTmpRate05

      pTmpRate06 = cls.GetValue(21)
      If pTmpRate06 = "0" Then
         pTmpRate06 = ""
      End If
      pData(18) = pTmpRate06

      pTmpRate07 = cls.GetValue(22)
      If pTmpRate07 = "0" Then
         pTmpRate07 = ""
      End If
      pData(19) = pTmpRate07

      pTmpRate08 = cls.GetValue(23)
      If pTmpRate08 = "0" Then
         pTmpRate08 = ""
      End If
      pData(20) = pTmpRate08

      pTmpRate09 = cls.GetValue(24)
      If pTmpRate09 = "0" Then
         pTmpRate09 = ""
      End If
      pData(21) = pTmpRate09

      pTmpRate10 = cls.GetValue(25)
      If pTmpRate10 = "0" Then
         pTmpRate10 = ""
      End If
      pData(22) = pTmpRate10

      pTmpRate11 = cls.GetValue(26)
      If pTmpRate11 = "0" Then
         pTmpRate11 = ""
      End If
      pData(23) = pTmpRate11

      pTmpRate12 = cls.GetValue(27)
      If pTmpRate12 = "0" Then
         pTmpRate12 = ""
      End If
      pData(24) = pTmpRate12

      pTmpRate13 = cls.GetValue(28)
      If pTmpRate13 = "0" Then
         pTmpRate13 = ""
      End If
      pData(25) = pTmpRate13

      pTmpRate14 = cls.GetValue(29)
      If pTmpRate14 = "0" Then
         pTmpRate14 = ""
      End If
      pData(26) = pTmpRate14

      pTmpRate15 = cls.GetValue(30)
      If pTmpRate15 = "0" Then
         pTmpRate15 = ""
      End If
      pData(27) = pTmpRate15

      pTmpRate16 = cls.GetValue(31)
      If pTmpRate16 = "0" Then
         pTmpRate16 = ""
      End If
      pData(28) = pTmpRate16

      pTmpRate17 = cls.GetValue(32)
      If pTmpRate17 = "0" Then
         pTmpRate17 = ""
      End If
      pData(29) = pTmpRate17

      pTmpRate18 = cls.GetValue(33)
      If pTmpRate18 = "0" Then
         pTmpRate18 = ""
      End If
      pData(30) = pTmpRate18

      pTmpRate19 = cls.GetValue(34)
      If pTmpRate19 = "0" Then
         pTmpRate19 = ""
      End If
      pData(31) = pTmpRate19

      pTmpRate20 = cls.GetValue(35)
      If pTmpRate20 = "0" Then
         pTmpRate20 = ""
      End If
      pData(32) = pTmpRate20

      mArray3.Add pData

   Next i
   
   GetForExportFile = True
   modeSearch = False
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetForExportFile")
   Err.Raise gErrhandler.LastErrNo, "GetForExportFile", gErrhandler.LastErrMsg
End Function


Private Sub cmdDetail2Add_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   modeSearch = False
   
   If myCmdDetailAdd Then
      If GetListForInsertInGrid Then
         screenModeDetail.Mode = Ready
         Call manageObjectDetail2(screenModeDetail.Mode)
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail2Add_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail2Del_Click()
   On Error GoTo ErrHandle
   Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long
   Dim row As Long
   Dim startRow As Long
   Dim numGroup As Long
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   row = GridEX2.row
   Call GetRowGroup(row, startRow, numGroup)
   For i = startRow To numGroup
      mArray2.Remove (startRow)
   Next i
   mGridEX2.Rebind
   
   
   
   If GridEX2.ItemCount < 1 Then
      mFlagAddDataInGrid2 = True
   Else
      mFlagAddDataInGrid2 = False
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail2Del_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

' ***** ปุ่ม แก้ไขรายการ อัตรานอกกรมทางหลวง (Edit Detail in Grid) *****
Private Sub CmdDetail2Edit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim row As Long
   
   row = GridEX1.row
   ' Get Data From Grid
   mEqTypeCode = mArray2(GridEX2.row, CONST_TMP_EQ_TYPE_CODE)
   mRentGroupCode = mArray2(GridEX2.row, CONST_TMP_RENT_GROUP_CODE)
   mEqModelCode = mArray2(GridEX2.row, CONST_TMP_EQ_MODEL_CODE)
   mEqYyyy = mArray2(GridEX2.row, CONST_TMP_EQ_YYYY)
   
   If GetDataInGridForUpdate Then
      Call myCmdEdit
   End If

   GridEX1.row = row
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdDetail2Edit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailDel_Click()
   On Error GoTo ErrHandle
   Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   Dim row As Long
   Dim startRow As Long
   Dim numGroup As Long
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   row = GridEX1.row
   Call GetRowGroup(row, startRow, numGroup)
   For i = startRow To numGroup
      mArray.Remove (startRow)
   Next i
   mGridEX.Rebind
   
   If GridEX1.ItemCount < 1 Then
      mFlagAddDataInGrid = True
   Else
      mFlagAddDataInGrid = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

' ***** ปุ่ม แก้ไขรายการ อัตรากรมทางหลวง (Edit Detail in Grid) *****
Private Sub cmdDetailEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim row As Long
   
   row = GridEX1.row
   
   ' Get Data From Grid
   mEqTypeCode = mArray(GridEX1.row, CONST_TMP_EQ_TYPE_CODE)
   mRentGroupCode = mArray(GridEX1.row, CONST_TMP_RENT_GROUP_CODE)
   mEqModelCode = mArray(GridEX1.row, CONST_TMP_EQ_MODEL_CODE)
   mEqYyyy = mArray(GridEX1.row, CONST_TMP_EQ_YYYY)
   
   If GetDataInGridForUpdate Then
      Call myCmdEdit
   End If

   GridEX1.row = row
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetDataInGridForUpdate() As Boolean
On Error GoTo ErrHandle
   Dim pData() As String
   Dim pTmpEqTypeCode As String
   Dim pTmpEqMakeCode As String
   Dim pTmpEqMakeName As String
   Dim pTmpRentGroupCode As String
   Dim pTmpEqModelCode As String
   Dim pTmpEqYyyy As String
   Dim i As Long
   Dim j As Long
   Dim row As Long
   Dim startRow As Long
   Dim numGroup As Long
   
   GetDataInGridForUpdate = False
   
   j = 0
   ReDim mRowDataInGridForUpdate(RENT_TYPE_NUM) As String
   mArrayForUpdate.Clear

   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
      row = GridEX1.row
      If row < 1 Then GoTo BEFORE_EXIT
      Call GetRowGroup(row, startRow, numGroup)
      For i = startRow To numGroup
         ReDim pData(CONST_COL_COUNT - 1) As String
         pData(CONST_CODE) = mArray(i, CONST_CODE)
         pData(CONST_NAME) = mArray(i, CONST_NAME)
         pData(CONST_EQ_MODEL_NAME) = mArray(i, CONST_EQ_MODEL_NAME)
         pData(CONST_EQ_YYYY) = mArray(i, CONST_EQ_YYYY)
         pData(CONST_RENT_GROUP_NAME) = mArray(i, CONST_RENT_GROUP_NAME)
         pData(CONST_RENT_TYPE_NAME) = mArray(i, CONST_RENT_TYPE_NAME)
         pData(CONST_MONTH_RATE_STEP) = mArray(i, CONST_MONTH_RATE_STEP)
         pData(CONST_RATE01_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE01_AMT))
         pData(CONST_RATE02_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE02_AMT))
         pData(CONST_RATE03_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE03_AMT))
         pData(CONST_RATE04_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE04_AMT))
         pData(CONST_RATE05_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE05_AMT))
         pData(CONST_RATE06_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE06_AMT))
         pData(CONST_RATE07_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE07_AMT))
         pData(CONST_RATE08_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE08_AMT))
         pData(CONST_RATE09_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE09_AMT))
         pData(CONST_RATE10_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE10_AMT))
         pData(CONST_RATE11_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE11_AMT))
         pData(CONST_RATE12_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE12_AMT))
         pData(CONST_RATE13_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE13_AMT))
         pData(CONST_RATE14_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE14_AMT))
         pData(CONST_RATE15_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE15_AMT))
         pData(CONST_RATE16_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE16_AMT))
         pData(CONST_RATE17_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE17_AMT))
         pData(CONST_RATE18_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE18_AMT))
         pData(CONST_RATE19_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE19_AMT))
         pData(CONST_RATE20_AMT - 1) = Unformat_rate(mArray(i, CONST_RATE20_AMT))
         pData(CONST_TMP_EQ_TYPE_CODE - 1) = mArray(i, CONST_TMP_EQ_TYPE_CODE)
         pData(CONST_TMP_RENT_GROUP_CODE - 1) = mArray(i, CONST_TMP_RENT_GROUP_CODE)
         pData(CONST_TMP_RENT_TYPE_CODE - 1) = mArray(i, CONST_TMP_RENT_TYPE_CODE)
         pData(CONST_TMP_RATE_D_ID - 1) = mArray(i, CONST_TMP_RATE_D_ID)
         pData(CONST_TMP_EQ_MAKE_CODE - 1) = mArray(i, CONST_TMP_EQ_MAKE_CODE)
         pData(CONST_TMP_EQ_MAKE_NAME - 1) = mArray(i, CONST_TMP_EQ_MAKE_NAME)
         pData(CONST_TMP_EQ_MODEL_CODE - 1) = mArray(i, CONST_TMP_EQ_MODEL_CODE)
         pData(CONST_TMP_EQ_YYYY - 1) = mArray(i, CONST_TMP_EQ_YYYY)
         mRowDataInGridForUpdate(j) = i
         j = j + 1
         mArrayForUpdate.Add pData
      Next i
      GetDataInGridForUpdate = True
   Else
   
      row = GridEX2.row
      If row < 1 Then GoTo BEFORE_EXIT
      Call GetRowGroup(row, startRow, numGroup)
      For i = startRow To numGroup
         ReDim pData(CONST_COL_COUNT - 1) As String
         pData(CONST_CODE) = mArray2(i, CONST_CODE)
         pData(CONST_NAME) = mArray2(i, CONST_NAME)
         pData(CONST_EQ_MODEL_NAME) = mArray2(i, CONST_EQ_MODEL_NAME)
         pData(CONST_EQ_YYYY) = mArray2(i, CONST_EQ_YYYY)
         pData(CONST_RENT_GROUP_NAME) = mArray2(i, CONST_RENT_GROUP_NAME)
         pData(CONST_RENT_TYPE_NAME) = mArray2(i, CONST_RENT_TYPE_NAME)
         pData(CONST_MONTH_RATE_STEP) = mArray2(i, CONST_MONTH_RATE_STEP)
         pData(CONST_RATE01_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE01_AMT))
         pData(CONST_RATE02_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE02_AMT))
         pData(CONST_RATE03_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE03_AMT))
         pData(CONST_RATE04_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE04_AMT))
         pData(CONST_RATE05_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE05_AMT))
         pData(CONST_RATE06_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE06_AMT))
         pData(CONST_RATE07_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE07_AMT))
         pData(CONST_RATE08_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE08_AMT))
         pData(CONST_RATE09_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE09_AMT))
         pData(CONST_RATE10_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE10_AMT))
         pData(CONST_RATE11_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE11_AMT))
         pData(CONST_RATE12_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE12_AMT))
         pData(CONST_RATE13_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE13_AMT))
         pData(CONST_RATE14_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE14_AMT))
         pData(CONST_RATE15_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE15_AMT))
         pData(CONST_RATE16_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE16_AMT))
         pData(CONST_RATE17_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE17_AMT))
         pData(CONST_RATE18_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE18_AMT))
         pData(CONST_RATE19_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE19_AMT))
         pData(CONST_RATE20_AMT - 1) = Format_Rate(mArray2(i, CONST_RATE20_AMT))
         pData(CONST_TMP_EQ_TYPE_CODE - 1) = mArray2(i, CONST_TMP_EQ_TYPE_CODE)
         pData(CONST_TMP_RENT_GROUP_CODE - 1) = mArray2(i, CONST_TMP_RENT_GROUP_CODE)
         pData(CONST_TMP_RENT_TYPE_CODE - 1) = mArray2(i, CONST_TMP_RENT_TYPE_CODE)
         pData(CONST_TMP_RATE_D_ID - 1) = mArray2(i, CONST_TMP_RATE_D_ID)
         pData(CONST_TMP_EQ_MAKE_CODE - 1) = mArray2(i, CONST_TMP_EQ_MAKE_CODE)
         pData(CONST_TMP_EQ_MAKE_NAME - 1) = mArray2(i, CONST_TMP_EQ_MAKE_NAME)
         pData(CONST_TMP_EQ_MODEL_CODE - 1) = mArray2(i, CONST_TMP_EQ_MODEL_CODE)
         pData(CONST_TMP_EQ_YYYY - 1) = mArray2(i, CONST_TMP_EQ_YYYY)
        
         mRowDataInGridForUpdate(j) = i
         j = j + 1
      
         mArrayForUpdate.Add pData

      Next i
      GetDataInGridForUpdate = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataInGridForUpdate")
   Err.Raise gErrhandler.LastErrNo, "GetDataInGridForUpdate", gErrhandler.LastErrMsg
End Function



Private Function myCmdDelete() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS252

   Set frm = New frmEMSS252
   
   mRateID = mRate_id
   mDocNo = txtDocNo.Text
   mDocDate = mskDate(0).Text
   mEffDate = mskDate(1).Text
   mRemark = txtRemark.Text
   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
      mRateRentGroupName = CONST_I_NAME
   Else
      mRateRentGroupName = CONST_O_NAME
   End If
   
   Load frm
   frm.show vbModal
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "myCmdDelete")
   Err.Raise gErrhandler.LastErrNo, "myCmdEdit", gErrhandler.LastErrMsg
End Function


Private Function myCmdEdit() As Boolean
On Error GoTo ErrHandle
   Dim frm As frmEMSS256_3
   Set frm = New frmEMSS256_3
   
   myCmdEdit = False
   
   mRateID = mRate_id
   mDocNo = txtDocNo.Text
   mDocDate = mskDate(0).Text
   mEffDate = mskDate(1).Text
   mExpDate = mskDate(2).Text
   mRemark = txtRemark.Text
   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
      mRateRentGroupName = CONST_I_NAME
   Else
      mRateRentGroupName = CONST_O_NAME
   End If
   
   frm.gARRAY_DATA = mArrayForUpdate
   
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      mArrayForUpdate.Clear
      Set mArrayForUpdate = frm.gARRAY_DATA_RETURN
      Call RenderDataForUpdateOnly
   End If

   Unload frm

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "myCmdEdit")
   Err.Raise gErrhandler.LastErrNo, "myCmdEdit", gErrhandler.LastErrMsg
End Function

Private Function RenderDataForUpdateOnly() As Boolean
On Error GoTo ErrHandle
   Dim pData() As String
   Dim pTmpEqMakeCode As String
   Dim pTmpRentGroupCode As String
   Dim i As Long
   'Dim j As Long
   Dim pRowUpdate As Long
   Dim pRate01 As String: Dim pRate02 As String
   Dim pRate03 As String: Dim pRate04 As String
   Dim pRate05 As String: Dim pRate06 As String
   Dim pRate07 As String: Dim pRate08 As String
   Dim pRate09 As String: Dim pRate10 As String
   Dim pRate11 As String: Dim pRate12 As String
   Dim pRate13 As String: Dim pRate14 As String
   Dim pRate15 As String: Dim pRate16 As String
   Dim pRate17 As String: Dim pRate18 As String
   Dim pRate19 As String: Dim pRate20 As String

   RenderDataForUpdateOnly = False
   
   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then

   If mArrayForUpdate.ItemCount > 0 Then
      ReDim pData(CONST_COL_COUNT - 1) As String
      For i = 1 To mArrayForUpdate.ItemCount
         pRowUpdate = CStr(mRowDataInGridForUpdate(i - 1))
         
         pRate01 = mArrayForUpdate(i, CONST_RATE01_AMT - 1)
         pRate02 = mArrayForUpdate(i, CONST_RATE02_AMT - 1)
         pRate03 = mArrayForUpdate(i, CONST_RATE03_AMT - 1)
         pRate04 = mArrayForUpdate(i, CONST_RATE04_AMT - 1)
         pRate05 = mArrayForUpdate(i, CONST_RATE05_AMT - 1)
         pRate06 = mArrayForUpdate(i, CONST_RATE06_AMT - 1)
         pRate07 = mArrayForUpdate(i, CONST_RATE07_AMT - 1)
         pRate08 = mArrayForUpdate(i, CONST_RATE08_AMT - 1)
         pRate09 = mArrayForUpdate(i, CONST_RATE09_AMT - 1)
         pRate10 = mArrayForUpdate(i, CONST_RATE10_AMT - 1)
         pRate11 = mArrayForUpdate(i, CONST_RATE11_AMT - 1)
         pRate12 = mArrayForUpdate(i, CONST_RATE12_AMT - 1)
         pRate13 = mArrayForUpdate(i, CONST_RATE13_AMT - 1)
         pRate14 = mArrayForUpdate(i, CONST_RATE14_AMT - 1)
         pRate15 = mArrayForUpdate(i, CONST_RATE15_AMT - 1)
         pRate16 = mArrayForUpdate(i, CONST_RATE16_AMT - 1)
         pRate17 = mArrayForUpdate(i, CONST_RATE17_AMT - 1)
         pRate18 = mArrayForUpdate(i, CONST_RATE18_AMT - 1)
         pRate19 = mArrayForUpdate(i, CONST_RATE19_AMT - 1)
         pRate20 = mArrayForUpdate(i, CONST_RATE20_AMT - 1)
         
         If (pRate01) & (pRate02) & (pRate03) & (pRate04) & (pRate05) _
           & (pRate06) & (pRate07) & (pRate08) & (pRate09) & (pRate10) _
           & (pRate11) & (pRate12) & (pRate13) & (pRate14) & (pRate15) _
           & (pRate16) & (pRate17) & (pRate18) & (pRate19) & (pRate20) = "" Then
           
           mArray(pRowUpdate, CONST_DETAIL) = "ยังไม่มี"
         Else
            mArray(pRowUpdate, CONST_DETAIL) = ""
         End If
         
         mArray(pRowUpdate, CONST_RATE01_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE01_AMT), True)
         mArray(pRowUpdate, CONST_RATE02_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE02_AMT))
         mArray(pRowUpdate, CONST_RATE03_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE03_AMT))
         mArray(pRowUpdate, CONST_RATE04_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE04_AMT))
         mArray(pRowUpdate, CONST_RATE05_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE05_AMT))
         mArray(pRowUpdate, CONST_RATE06_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE06_AMT))
         mArray(pRowUpdate, CONST_RATE07_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE07_AMT))
         mArray(pRowUpdate, CONST_RATE08_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE08_AMT))
         mArray(pRowUpdate, CONST_RATE09_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE09_AMT))
         mArray(pRowUpdate, CONST_RATE10_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE10_AMT))
         mArray(pRowUpdate, CONST_RATE11_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE11_AMT))
         mArray(pRowUpdate, CONST_RATE12_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE12_AMT))
         mArray(pRowUpdate, CONST_RATE13_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE13_AMT))
         mArray(pRowUpdate, CONST_RATE14_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE14_AMT))
         mArray(pRowUpdate, CONST_RATE15_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE15_AMT))
         mArray(pRowUpdate, CONST_RATE16_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE16_AMT))
         mArray(pRowUpdate, CONST_RATE17_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE17_AMT))
         mArray(pRowUpdate, CONST_RATE18_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE18_AMT))
         mArray(pRowUpdate, CONST_RATE19_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE19_AMT))
         mArray(pRowUpdate, CONST_RATE20_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE20_AMT))
         
         'mArray.Add pData
      Next i
   End If
   
   mGridEX.Rebind
   
   Else
      If mArrayForUpdate.ItemCount > 0 Then
      ReDim pData(CONST_COL_COUNT - 1) As String
      For i = 1 To mArrayForUpdate.ItemCount
         pRowUpdate = CStr(mRowDataInGridForUpdate(i - 1))
         pRate01 = mArrayForUpdate(i, CONST_RATE01_AMT - 1)
         pRate02 = mArrayForUpdate(i, CONST_RATE02_AMT - 1)
         pRate03 = mArrayForUpdate(i, CONST_RATE03_AMT - 1)
         pRate04 = mArrayForUpdate(i, CONST_RATE04_AMT - 1)
         pRate05 = mArrayForUpdate(i, CONST_RATE05_AMT - 1)
         pRate06 = mArrayForUpdate(i, CONST_RATE06_AMT - 1)
         pRate07 = mArrayForUpdate(i, CONST_RATE07_AMT - 1)
         pRate08 = mArrayForUpdate(i, CONST_RATE08_AMT - 1)
         pRate09 = mArrayForUpdate(i, CONST_RATE09_AMT - 1)
         pRate10 = mArrayForUpdate(i, CONST_RATE10_AMT - 1)
         pRate11 = mArrayForUpdate(i, CONST_RATE11_AMT - 1)
         pRate12 = mArrayForUpdate(i, CONST_RATE12_AMT - 1)
         pRate13 = mArrayForUpdate(i, CONST_RATE13_AMT - 1)
         pRate14 = mArrayForUpdate(i, CONST_RATE14_AMT - 1)
         pRate15 = mArrayForUpdate(i, CONST_RATE15_AMT - 1)
         pRate16 = mArrayForUpdate(i, CONST_RATE16_AMT - 1)
         pRate17 = mArrayForUpdate(i, CONST_RATE17_AMT - 1)
         pRate18 = mArrayForUpdate(i, CONST_RATE18_AMT - 1)
         pRate19 = mArrayForUpdate(i, CONST_RATE19_AMT - 1)
         pRate20 = mArrayForUpdate(i, CONST_RATE20_AMT - 1)
         
         If (pRate01) & (pRate02) & (pRate03) & (pRate04) & (pRate05) _
           & (pRate06) & (pRate07) & (pRate08) & (pRate09) & (pRate10) _
           & (pRate11) & (pRate12) & (pRate13) & (pRate14) & (pRate15) _
           & (pRate16) & (pRate17) & (pRate18) & (pRate19) & (pRate20) = "" Then
           
           mArray2(pRowUpdate, CONST_DETAIL) = "ยังไม่มี"
         Else
            mArray2(pRowUpdate, CONST_DETAIL) = ""
         End If
         
         mArray2(pRowUpdate, CONST_RATE01_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE01_AMT), True)
         mArray2(pRowUpdate, CONST_RATE02_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE02_AMT))
         mArray2(pRowUpdate, CONST_RATE03_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE03_AMT))
         mArray2(pRowUpdate, CONST_RATE04_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE04_AMT))
         mArray2(pRowUpdate, CONST_RATE05_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE05_AMT))
         mArray2(pRowUpdate, CONST_RATE06_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE06_AMT))
         mArray2(pRowUpdate, CONST_RATE07_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE07_AMT))
         mArray2(pRowUpdate, CONST_RATE08_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE08_AMT))
         mArray2(pRowUpdate, CONST_RATE09_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE09_AMT))
         mArray2(pRowUpdate, CONST_RATE10_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE10_AMT))
         mArray2(pRowUpdate, CONST_RATE11_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE11_AMT))
         mArray2(pRowUpdate, CONST_RATE12_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE12_AMT))
         mArray2(pRowUpdate, CONST_RATE13_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE13_AMT))
         mArray2(pRowUpdate, CONST_RATE14_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE14_AMT))
         mArray2(pRowUpdate, CONST_RATE15_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE15_AMT))
         mArray2(pRowUpdate, CONST_RATE16_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE16_AMT))
         mArray2(pRowUpdate, CONST_RATE17_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE17_AMT))
         mArray2(pRowUpdate, CONST_RATE18_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE18_AMT))
         mArray2(pRowUpdate, CONST_RATE19_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE19_AMT))
         mArray2(pRowUpdate, CONST_RATE20_AMT) = Format_Rate(mArrayForUpdate(i, CONST_RATE20_AMT))
         
         'mArray.Add pData
      Next i
   End If
   
   mGridEX2.Rebind
   
   End If
   
   RenderDataForUpdateOnly = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderDataForUpdateOnly")
   Err.Raise gErrhandler.LastErrNo, "RenderDataForUpdateOnly", gErrhandler.LastErrMsg
End Function


Private Sub cmdExportFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If myCurrentRate Then
      modeSearch = True
      If GetForExportFile Then
         Dim pFileName As String
         pFileName = mToFile
         If ExportFile.ExportFile(pFileName, mColumnName, mArray3) Then GoTo BEFORE_EXIT
         Call MsgBox(GetMsg(Export_Complete), vbInformation)
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExportFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImportFile_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS232_3
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS232_3
   frm.ImportOrExportFlag = True
   Load frm
   frm.show vbModal
   
   If frm.isConFirm Then
      Dim pFileName As String
      pFileName = Trim$(frm.filename)
      If pFileName = "" Then GoTo BEFORE_EXIT
      If Not ImportFile(pFileName) Then GoTo BEFORE_EXIT
      Call MsgBox(GetMsg(Import_Complete), vbInformation)
      txtDocNo.Text = Trim$(mDocNo)
      mLock.UnlockUI
      Call txtDocNo_KeyDown(13, 0)
   End If

   Unload frm

   mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImportFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ImportFile(path As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim arrData As Collection
Dim pData() As String
Dim tmpData As String
Dim i As Long
Dim j As Long
Dim tmp As String
Dim sMonth As String
Dim sYear As String
Dim isHeader As Boolean
Dim isDetail As Boolean
Dim pRateDoh As String
Dim pTmpRateAmt As String
ImportFile = False

   Dim cls As clsImportFile
   Set cls = New clsImportFile
   Dim FileData As TextStream
   Dim count As Long
   If Not cls.OpenFile(path, FileData, COL_IMPORT_DETAIL.count) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT

   Set arrData = cls.data
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   isDetail = False
   isHeader = False
   count = 0
   
   For i = 1 To arrData.count

      ReDim pData(COL_IMPORT_DETAIL.count) As String
      
      pData = arrData(i)
      tmp = ""
      For j = 0 To COL_IMPORT_DETAIL.count
         tmp = tmp & pData(j)
         If pData(j) <> "" Then Exit For
      Next j
      If tmp = "" Then GoTo NEXT_LOOP

      If Not isHeader And Not isDetail And pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_DATA_HEADER Then
         isHeader = True
         If Not ValidateFileHeader(pData, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "DOC_NO", pData(COL_IMPORT_HEADER.HEADER_DOC_NO)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEADER_DOC_DATE))) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEADER_EFF_DATE))) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "EXP_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEADER_EXP_DATE))) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REMARK", pData(COL_IMPORT_HEADER.HEADER_REMARK)) Then GoTo BEFORE_EXIT

         GoTo NEXT_LOOP
      End If
      
      If isHeader And Not isDetail And pData(COL_IMPORT_DETAIL.DETAIL_BOOKMARK) = FILE_BOOKMARK_DEATIL Then
         isDetail = True
         GoTo NEXT_LOOP
      End If
      
      mFlagCheckRateAmt = False
      If Not ValidateFileDetail(pData, i) Then GoTo BEFORE_EXIT
      
      pRateDoh = pData(COL_IMPORT_DETAIL.RATE_DOH_FLAG)
      If pRateDoh = CONST_IMPORT_RATE_DOH_FLAG_I Then
         pRateDoh = CONST_RATE_DOH_FLAG_I
      ElseIf pRateDoh = CONST_IMPORT_RATE_DOH_FLAG_O Then
         pRateDoh = CONST_RATE_DOH_FLAG_O
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, "อัตราค่าเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_DOH_FLAG", pRateDoh, count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", pData(COL_IMPORT_DETAIL.EQ_TYPE_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_GROUP_CODE", pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MAKE_CODE", pData(COL_IMPORT_DETAIL.EQ_MAKE_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_TYPE_NAME", pData(COL_IMPORT_DETAIL.RENT_TYPE_NAME), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MODEL_CODE", pData(COL_IMPORT_DETAIL.EQ_MODEL_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_YYYY", pData(COL_IMPORT_DETAIL.EQ_YYYY), count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE01_AMT) <> "" Then
         'pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE01_AMT), 2)
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE01_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE01_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE02_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE02_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE02_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE03_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE03_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE03_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE04_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE04_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE04_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE05_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE05_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE05_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE06_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE06_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE06_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE07_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE07_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE07_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE08_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE08_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE08_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE09_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE09_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE09_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE10_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE10_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE10_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE11_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE11_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE11_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
    
      If pData(COL_IMPORT_DETAIL.RATE12_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE12_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE12_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
    
      If pData(COL_IMPORT_DETAIL.RATE13_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE13_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE13_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE14_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE14_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE14_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE15_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE15_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE15_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE16_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE16_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE16_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE17_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE17_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE17_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE18_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE18_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE18_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE19_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE19_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE19_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
      If pData(COL_IMPORT_DETAIL.RATE20_AMT) <> "" Then
         pTmpRateAmt = Format_Number(pData(COL_IMPORT_DETAIL.RATE20_AMT), 2, False)
      Else
         pTmpRateAmt = ""
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE20_AMT", pTmpRateAmt, count) Then GoTo BEFORE_EXIT
      
count = count + 1
NEXT_LOOP:
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", count) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_ImpRateEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   mDocNo = gSASc.SASDGetValue(rcode, "DOC_NO")
   
ImportFile = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function

Private Function ValidateFileDetail(pData() As String, row As Long) As Boolean
On Error GoTo ErrHandle
ValidateFileDetail = False
   
   Dim strMsg As String
   Dim pTmpRateAmt As String
   Dim pTmp1 As String
   Dim pTmp2 As String
   
   Dim dohLen As Long
   Dim pTmpPositionPoint As Long
   Dim pTmpRateAmtPos As Long
   Dim i As Long
      
   Dim pTmp3 As Double
   Dim pTmp4 As Double
   Dim pTmpDataForCheck1 As Double
   Dim pTmpDataForCheck2 As Double
   
   
   
   strMsg = " บรรทัดที่ " & row + 1 & " "
   
' ***** Check RATE_DOH_FLAG *****
   If pData(COL_IMPORT_DETAIL.RATE_DOH_FLAG) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อัตราค่าเช่า" & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(pData(COL_IMPORT_DETAIL.RATE_DOH_FLAG)) = CONST_IMPORT_RATE_DOH_FLAG_I Then
   ElseIf Trim$(pData(COL_IMPORT_DETAIL.RATE_DOH_FLAG)) = CONST_IMPORT_RATE_DOH_FLAG_O Then
   Else
      Call GetResMsg(0, GetMsg(Invalid_Data, "อัตราค่าเช่า" & " " & strMsg, " ข้อมูลต้องเป็น 'ใน' หรือ 'นอก' เท่านั้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
' ***** Check EQ_TYPE_CODE *****
   If pData(COL_IMPORT_DETAIL.EQ_TYPE_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล" & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.EQ_TYPE_CODE)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล" & " " & strMsg, " ข้อมูลต้องมี 2 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

' ***** Check RENT_GROUP_CODE *****
   If pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสกลุ่มเครื่องจักรกล" & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสกลุ่มเครื่องจักรกล" & " " & strMsg, " ข้อมูลต้องมี 2 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
' ***** Check EQ_MAKE_CODE *****
   If pData(COL_IMPORT_DETAIL.EQ_MAKE_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสยี่ห้อเครื่องจักรกล" & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.EQ_MAKE_CODE)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสยี่ห้อเครื่องจักรกล" & " " & strMsg, " ข้อมูลต้องมี 3 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
' ***** Check EQ_MODEL_CODE *****
   If pData(COL_IMPORT_DETAIL.EQ_MODEL_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสรุ่นเครื่องจักรกล" & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.EQ_MODEL_CODE)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสรุ่นเครื่องจักรกล" & " " & strMsg, "ข้อมูลต้องมี 3 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
' ***** Check EQ_YYYY *****
   If pData(COL_IMPORT_DETAIL.EQ_YYYY) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีที่ผลิต" & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(pData(COL_IMPORT_DETAIL.EQ_YYYY)) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีที่ผลิต" & " " & strMsg, "ต้องเป็นตัวเลขเท่านั้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.EQ_YYYY)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปีที่ผลิต" & " " & strMsg, "ต้องเป็นตัวเลข 4 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   
' ***** Check RENT_TYPE_NAME *****
   If pData(COL_IMPORT_DETAIL.RENT_TYPE_NAME) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทค่าเช่า" & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.RENT_TYPE_NAME)) > 50 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประเภทค่าเช่า" & " " & strMsg, "ไม่เกิน 50 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If


   pTmp3 = 0
   pTmp4 = 0

' ***** Check RATE_AMT  All *****
   For i = 1 To 20
      pTmpRateAmtPos = 0
      pTmpRateAmtPos = i + 7
            
      pTmpRateAmt = Trim$(pData(pTmpRateAmtPos))
      
      If pTmpRateAmt = "" Then
         If i = 1 Then
            pTmp3 = Format_Number(pTmpRateAmt, 2)
         End If
      Else

         If Not IsNumeric(pTmpRateAmt) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, " ข้อมูลต้องเป็นตัวเลข โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If

         If val(pTmpRateAmt) < 0 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, " ข้อมูลต้องไม่น้อยกว่า 0 โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
   

         pTmpPositionPoint = InStr(pTmpRateAmt, ".")
         If pTmpPositionPoint > 0 Then
         ' *** Check ว่า ห้ามมีจุดทศนิยมเกิน 1 จุด ***
            Dim pTmpStr As String
            pTmpStr = Mid$(pTmpRateAmt, pTmpPositionPoint + 1, Len(pTmpRateAmt))
            If InStr(pTmpStr, ".") > 0 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, strMsg, " มีจุดทศนิยมเกิน 1 จุด โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         ' *** End Check ว่า ห้ามมีจุดทศนิยมเกิน 1 จุด ***
         
            pTmp1 = ""
            pTmp2 = ""
            pTmp1 = Mid$(pTmpRateAmt, 1, pTmpPositionPoint - 1)
            pTmp2 = Mid$(pTmpRateAmt, pTmpPositionPoint + 1, Len(pTmpRateAmt) - pTmpPositionPoint)
      
            If Not IsNumeric(pTmp1) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " (หน้าจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
            If Not IsNumeric(pTmp2) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " (หลังจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
      
            If Len(pTmp1) > 7 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, " ตัวเลขหน้าจุดทศนิยมต้องไม่เกิน 7 หลัก โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
            If Len(pTmp2) > 2 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, " ตัวเลขหลังจุดทศนิยมต้องไม่เกิน 2 หลัก โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         Else
            If Not IsNumeric(pTmpRateAmt) Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, " ข้อมูลต้องเป็นตัวเลข โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
            If Len(pTmpRateAmt) > 7 Then
               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, " ตัวเลขต้องไม่เกิน 7 หลัก โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         End If
      
         If i = 1 Then
            pTmp3 = pTmpRateAmt
         End If
      
      End If
      
      If pTmpRateAmt <> "" Then
         pTmpDataForCheck1 = Format_Number(pTmpRateAmt, 2)
         If i <> 1 Then
            If mFlagCheckRateAmt Then
               If pTmpDataForCheck2 < pTmpDataForCheck1 Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, " ข้อมูลต้องน้อยกว่าหรือเท่ากับ " & pTmpDataForCheck2 & " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  GoTo BEFORE_EXIT
               End If
            End If
            mFlagCheckRateAmt = True
         End If
         pTmpDataForCheck2 = pTmpDataForCheck1
         pTmp4 = pTmp4 + Format_Number(pTmpRateAmt, 2)
      End If

   Next i
   
   If pTmp4 > 0 Then
      If pTmp3 <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ขั้นที่ 1 " & " " & strMsg & "เนื่องจากข้อมูลต้องไม่เท่ากับ ว่าง หรือ 0 โปรดระบุใหม่", "เนื่องจากข้อมูลต้องไม่เท่ากับ ว่าง หรือ 0 โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   
   

   

   



   
   
'   pTmp3 = 0
'   pTmp4 = 0
'
'' ***** Check RATE_AMT  All *****
'   For i = 1 To 20
'      pTmpRateAmtPos = 0
'      pTmpRateAmtPos = i + 7
'
'      pTmpRateAmt = Trim$(pData(pTmpRateAmtPos))
'
'      If pTmpRateAmt = "" Then
'         If i = 1 Then
'            pTmp3 = Format_Number(pTmpRateAmt, 2)
'         End If
'      Else
'
'
'         If val(pTmpRateAmt) <= 0 Then
'            Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, "เนื่องจากข้อมูลต้องไม่เท่ากับ 0"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            GoTo BEFORE_EXIT
'         End If
'
'         pTmpRateAmt = Format_Number(pTmpRateAmt, 2)
'
'         pTmpPositionPoint = InStr(pTmpRateAmt, ".")
'         If pTmpPositionPoint > 0 Then
'            pTmp1 = ""
'            pTmp2 = ""
'            pTmp1 = Mid$(pTmpRateAmt, 1, pTmpPositionPoint - 1)
'            pTmp2 = Mid$(pTmpRateAmt, pTmpPositionPoint + 1, Len(pTmpRateAmt) - pTmpPositionPoint)
'
'            If Not IsNumeric(pTmp1) Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " (หน้าจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
'            If Not IsNumeric(pTmp2) Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " (หลังจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
'
'            If Len(pTmp1) > 7 Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, "ตัวเลขหน้าจุดทศนิยมต้องไม่เกิน 7 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
'            If Len(pTmp2) > 2 Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, "ตัวเลขหลังจุดทศนิยมต้องไม่เกิน 2 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
'         Else
'            If Not IsNumeric(pTmpRateAmt) Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
'            If Len(pTmpRateAmt) > 7 Then
'               Call GetResMsg(0, GetMsg(Invalid_Data, "ขั้นที่ " & i & " " & strMsg, "ไม่เกิน 7 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               GoTo BEFORE_EXIT
'            End If
'         End If
'
'         If i = 1 Then
'            pTmp3 = pTmpRateAmt
'         End If
'
'      End If
'
'
'      pTmp4 = pTmp4 + Format_Number(pTmpRateAmt, 2)
'
'   Next i
'
'   If pTmp4 > 0 Then
'      If pTmp3 <= 0 Then
'         Call GetResMsg(0, GetMsg(Missing_Data, "ขั้นที่ 1 " & " " & strMsg, "เนื่องจากข้อมูลต้องไม่เท่ากับ ว่าง หรือ 0"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   ValidateFileDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateFileHeader(pData() As String, row As Long) As Boolean
On Error GoTo ErrHandle

   ValidateFileHeader = False
   
   Dim strMsg As String
   Dim pTmpDocDate As String
   Dim pTmpEffDate As String
   Dim pTmpExpDate As String
   
   Dim pTmpDD As String
   Dim pTmpMM As String
   Dim pTmpYYYY As String
   
   Dim pTmpPositionSlash1 As Long
   Dim pTmpPositionSlash2 As Long
   
   strMsg = " บรรทัดที่ " & row + 1 & " "

' ***** Check Header DOC_NO *****
   If pData(COL_IMPORT_HEADER.HEADER_DOC_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_HEADER.HEADER_DOC_NO)) > 40 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDocNo.Caption & " " & strMsg & "ไม่เกิน 40 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
      
      
' ***** Check Header DOC_DATE *****
   pTmpDocDate = pData(COL_IMPORT_HEADER.HEADER_DOC_DATE)
   If pTmpDocDate = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocDate(1).Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pTmpDocDate) <> 10 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDocDate(1).Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(pTmpDocDate, True, , lblDocDate(1).Caption & " " & strMsg, , False) Then GoTo BEFORE_EXIT
     
' ***** Check Header EFF_DATE *****
   
   pTmpEffDate = pData(COL_IMPORT_HEADER.HEADER_EFF_DATE)
   If Not Validate_Date(pTmpEffDate, False, , lblEffDate(2).Caption & " " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If
  
   
   
' ***** Check Header EXP_DATE *****
   
   pTmpExpDate = pData(COL_IMPORT_HEADER.HEADER_EXP_DATE)
   
   If Not Validate_Date(pTmpExpDate, False, , lblExpDate.Caption & " " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If
   


   
' ***** Check Header REMARK *****
   If pData(COL_IMPORT_HEADER.HEADER_REMARK) <> "" Then
      If Len(pData(COL_IMPORT_HEADER.HEADER_REMARK)) > 250 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRemark.Caption & " " & strMsg & "ไม่เกิน 250 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

   End If

   ValidateFileHeader = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileHeader")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileHeader", gErrhandler.LastErrMsg
End Function

'Private Function GetDataForm_frmEMSS284() As Boolean
'On Error GoTo ErrHandle
'   Dim frm As frmEMSS284
'
'   GetDataForm_frmEMSS284 = False
'
'   Set frm = New frmEMSS284
'   Load frm
'   frm.Show vbModal
'   If Not frm.SelectCancel Then
'      mDateFrom = frm.DateFrom
'      mDateTo = frm.DateTo
'      mTmpPathName = frm.TmpPathName
'      mFlagCurrent = frm.FlagCurrent
'   End If
'
'   Unload frm
'
'   GetDataForm_frmEMSS284 = True
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "GetDataForm_frmEMSS284")
'   Err.Raise gErrhandler.LastErrNo, "GetDataForm_frmEMSS284", gErrhandler.LastErrMsg
'End Function

Private Function ExportFileData() As Boolean
'Dim pSASD As Long
'Dim rcode As Long
'Dim sData As String
'Dim pData() As String
'Dim sDOC_NO As String, sDoc_no_like As String
'Dim sDOH_ID As String
'Dim sDateFrom As String
'Dim sDateTo As String
'Dim sFormat As String
'Dim pDataReturn() As String
'Dim lngRowCount As Long, lngColCount As Long
'Dim RowCount As Long
'
'
'      Dim pRateDID As String
'      Dim pRateDohFlag As String
'      Dim pRentTypeCode As String
'      Dim pEqMakeCode As String
'      Dim pRentGroupCode As String
'      Dim pRentGroupName As String
'      Dim pRentTypeName As String
'      Dim pRate01Amt As String
'      Dim pRate02Amt As String
'      Dim pRate03Amt As String
'      Dim pRate04Amt As String
'      Dim pRate05Amt As String
'      Dim pRate06Amt As String
'      Dim pRate07Amt As String
'      Dim pRate08Amt As String
'      Dim pRate09Amt As String
'      Dim pRate10Amt As String
'      Dim pRate11Amt As String
'      Dim pRate12Amt As String
'      Dim pRate13Amt As String
'      Dim pRate14Amt As String
'      Dim pRate15Amt As String
'      Dim pRate16Amt As String
'      Dim pRate17Amt As String
'      Dim pRate18Amt As String
'      Dim pRate19Amt As String
'      Dim pRate20Amt As String
'      Dim pMonthRateStep As String
'
''   Dim pCreateUser As String
''   Dim pCreateDatetime As String
''   Dim pUpdateUser As String
''   Dim pUpdateDatetime As String
'
'Dim cls As clsPipeData
'
'Dim sTmp1 As String
'Dim sTmp2 As String
'Dim sCheckStatus As Boolean
'
'Dim i As Long
'
'   sTmp1 = ""
'   sTmp2 = ""
'   sCheckStatus = False
'
'   ExportFileData = False
'
'   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'      mArray.Clear
'   Else
'      mArray2.Clear
'   End If
'
'   pSASD = gSASc.SASDAlloc
'
'   'input Data
'   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'
'   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDocNo.Text)) Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", mEqMakeCode) Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", mRentGroupCode) Then
'      GoTo BEFORE_EXIT
'   End If
'   If Not SASDAddVar(gSASc, pSASD, "RATE_DOH_FLAG", mRateDohFlag) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not CallService(gSASc, "E2_GetRateRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'
'   'Check data
'   If Not SASDShow_Return_Get(gSASc, rcode) Then
'      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'         mArray.Clear
'         mGridEX.Rebind
'      Else
'         mArray2.Clear
'         mGridEX2.Rebind
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   'Output Data
'   'lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
'   RowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
'   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
'   ReDim pDataReturn(lngColCount - 1) As String
'   ReDim pData(CONST_COL_COUNT - 1) As String
'
'
'   If modeSearch Then
'
'
'   ' *** Get Data Header ***
'   mRateID = SASDGetValue(gSASc, rcode, "RATE_ID")
'   mRate_id = mRateID
'   mDocNo = SASDGetValue(gSASc, rcode, "DOC_NO")
'   mDocDate = SASDGetValue(gSASc, rcode, "DOC_DATE")
'   mEffDate = SASDGetValue(gSASc, rcode, "EFF_DATE")
'   mRemark = SASDGetValue(gSASc, rcode, "REMARK")
'   txtCreateUser.Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
'   txtCreateDate.Text = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
'   txtUpdateUser.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
'   txtUpdateDate.Text = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
'
'
'   ' *** Get Data Detail ***
''   sData = SASDGetValue(gSASc, rcode, "RECORD_COUNT")
''   RowCount = val(sData)
'
'   If RowCount < 1 Then GoTo BEFORE_EXIT
'
'   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'      mArray.Clear
'      mGridEX.Rebind
'   Else
'      mArray2.Clear
'      mGridEX2.Rebind
'   End If
'
'   Set cls = New clsPipeData
'   If Not cls.init(gSASc, RowPipe, RowCount, CONST_SER_COL_COUNT + 2, rcode) Then GoTo BEFORE_EXIT
'
'   ReDim pData(CONST_COL_COUNT - 1) As String
'   'ReDim mTmpDataCancelDate(RowCount) As String
'
'   For i = 0 To RowCount - 1
'
'      Call cls.SetValue(i, "RECORD")
'
'      pRateDID = cls.GetValue(i)
'      pRateDohFlag = cls.GetValue(i)
'      pRentTypeCode = cls.GetValue(i)
'      pEqMakeCode = cls.GetValue(i)
'      pRentGroupCode = cls.GetValue(i)
'      pRentGroupName = cls.GetValue(i)
'      pRentTypeName = cls.GetValue(i)
'
'      pRate01Amt = cls.GetValue(i)
'      pRate02Amt = cls.GetValue(i)
'      pRate03Amt = cls.GetValue(i)
'      pRate04Amt = cls.GetValue(i)
'      pRate05Amt = cls.GetValue(i)
'      pRate06Amt = cls.GetValue(i)
'      pRate07Amt = cls.GetValue(i)
'      pRate08Amt = cls.GetValue(i)
'      pRate09Amt = cls.GetValue(i)
'      pRate10Amt = cls.GetValue(i)
'      pRate11Amt = cls.GetValue(i)
'      pRate12Amt = cls.GetValue(i)
'      pRate13Amt = cls.GetValue(i)
'      pRate14Amt = cls.GetValue(i)
'      pRate15Amt = cls.GetValue(i)
'      pRate16Amt = cls.GetValue(i)
'      pRate17Amt = cls.GetValue(i)
'      pRate18Amt = cls.GetValue(i)
'      pRate19Amt = cls.GetValue(i)
'      pRate20Amt = cls.GetValue(i)
'      pMonthRateStep = cls.GetValue(i)
'
'
'      pData(CONST_CODE) = pEqMakeCode & "-" & pRentGroupCode
'      pData(CONST_NAME) = pRentGroupName
'      pData(CONST_RENT_TYPE_NAME) = pRentTypeName
'      pData(CONST_MONTH_RATE_STEP) = pMonthRateStep
'      pData(CONST_RATE01_AMT) = pRate01Amt
'      pData(CONST_RATE02_AMT) = pRate02Amt
'      pData(CONST_RATE03_AMT) = pRate03Amt
'      pData(CONST_RATE04_AMT) = pRate04Amt
'      pData(CONST_RATE05_AMT) = pRate05Amt
'      pData(CONST_RATE06_AMT) = pRate06Amt
'      pData(CONST_RATE07_AMT) = pRate07Amt
'      pData(CONST_RATE08_AMT) = pRate08Amt
'      pData(CONST_RATE09_AMT) = pRate09Amt
'      pData(CONST_RATE10_AMT) = pRate10Amt
'      pData(CONST_RATE11_AMT) = pRate11Amt
'      pData(CONST_RATE12_AMT) = pRate12Amt
'      pData(CONST_RATE13_AMT) = pRate13Amt
'      pData(CONST_RATE14_AMT) = pRate14Amt
'      pData(CONST_RATE15_AMT) = pRate15Amt
'      pData(CONST_RATE16_AMT) = pRate16Amt
'      pData(CONST_RATE17_AMT) = pRate17Amt
'      pData(CONST_RATE18_AMT) = pRate18Amt
'      pData(CONST_RATE19_AMT) = pRate19Amt
'      pData(CONST_RATE20_AMT) = pRate20Amt
'      pData(CONST_TMP_EQ_MAKE_CODE) = pEqMakeCode
'      pData(CONST_TMP_RENT_GROUP_CODE) = pRentGroupCode
'      pData(CONST_TMP_RENT_TYPE_CODE) = pRentTypeCode
'      pData(CONST_TMP_RATE_D_ID) = pRateDID
'
'
'      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'         mArray.Add pData
'         sCheckStatus = True
'      Else
'         mArray2.Add pData
'         sCheckStatus = True
'      End If
'
'   Next i
'
'   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'      mGridEX.Rebind
'      GetRateRentGroupD = True
'      modeSearch = False
'   Else
'      mGridEX2.Rebind
'      GetRateRentGroupD = True
'      modeSearch = False
'   End If
'
'   ' Fill Data
'   txtDocNo.Text = mDocNo
'   mskDate(0).Text = ThaiDate(mDocDate)
'   mskDate(1).Text = ThaiDate(mEffDate)
'   txtRemark.Text = mRemark
'
'   mFlagCheck = True
'
''   For i = 0 To lngRowCount - 1
''      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
''
''
''         If pDataReturn(2) <> sTmp1 Or pDataReturn(3) <> sTmp2 Then
''            pData(CONST_EQ_MAKE_CODE) = pDataReturn(2) & "-" & pDataReturn(3)
''            pData(CONST_RENT_GROUP_NAME) = pDataReturn(4)
''            sTmp1 = pDataReturn(2)
''            sTmp2 = pDataReturn(3)
''         Else
''            pData(CONST_EQ_MAKE_CODE) = ""
''            pData(CONST_RENT_GROUP_NAME) = ""
''         End If
''
''
''         pData(CONST_RENT_TYPE_NAME) = pDataReturn(5)
''
''         pData(CONST_RATE01_AMT) = pDataReturn(6)
''         pData(CONST_RATE02_AMT) = pDataReturn(7)
''         pData(CONST_RATE03_AMT) = pDataReturn(8)
''         pData(CONST_RATE04_AMT) = pDataReturn(9)
''         pData(CONST_RATE05_AMT) = pDataReturn(10)
''         pData(CONST_RATE06_AMT) = pDataReturn(11)
''         pData(CONST_RATE07_AMT) = pDataReturn(12)
''         pData(CONST_RATE08_AMT) = pDataReturn(13)
''         pData(CONST_RATE09_AMT) = pDataReturn(14)
''         pData(CONST_RATE10_AMT) = pDataReturn(15)
''         pData(CONST_RATE11_AMT) = pDataReturn(16)
''         pData(CONST_RATE12_AMT) = pDataReturn(17)
''         pData(CONST_RATE13_AMT) = pDataReturn(18)
''         pData(CONST_RATE14_AMT) = pDataReturn(19)
''         pData(CONST_RATE15_AMT) = pDataReturn(20)
''         pData(CONST_RATE16_AMT) = pDataReturn(21)
''
''         pData(CONST_EQ_MAKE_CODE_TMP) = pDataReturn(2)
''         pData(CONST_RENT_GROUP_CODE_TMP) = pDataReturn(3)
''
''         If pDataReturn(1) = CONST_RATE_DOH_FLAG_I Then
''            mArray.Add pData
''            sCheckStatus = True
''            'cmdDetailAdd.enabled = False
''         End If
''
''         If pDataReturn(1) = CONST_RATE_DOH_FLAG_O Then
''            mArray2.Add pData
''            sCheckStatus = True
''            'cmdDetail2Add.enabled = False
''         End If
''
''   Next i
''   mGridEX.Rebind
''   mGridEX2.Rebind
''   GetRateRentGroupD = True
''   modeSearch = False
'
'Else
'
''   For i = 0 To lngRowCount - 1
''
''      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
''
''      If pDataReturn(1) = mRateDohFlag Then
''
''         If pDataReturn(2) <> sTmp1 Or pDataReturn(3) <> sTmp2 Then
''            pData(CONST_EQ_MAKE_CODE) = pDataReturn(2) & "-" & pDataReturn(3)
''            pData(CONST_RENT_GROUP_NAME) = pDataReturn(4)
''            sTmp1 = pDataReturn(2)
''            sTmp2 = pDataReturn(3)
''         Else
''            pData(CONST_EQ_MAKE_CODE) = ""
''            pData(CONST_RENT_GROUP_NAME) = ""
''         End If
''
''         'pData(CONST_RENT_GROUP_NAME) = pDataReturn(4)
''         pData(CONST_RENT_TYPE_NAME) = pDataReturn(5)
''
''         pData(CONST_RATE01_AMT) = pDataReturn(6)
''         pData(CONST_RATE02_AMT) = pDataReturn(7)
''         pData(CONST_RATE03_AMT) = pDataReturn(8)
''         pData(CONST_RATE04_AMT) = pDataReturn(9)
''         pData(CONST_RATE05_AMT) = pDataReturn(10)
''         pData(CONST_RATE06_AMT) = pDataReturn(11)
''         pData(CONST_RATE07_AMT) = pDataReturn(12)
''         pData(CONST_RATE08_AMT) = pDataReturn(13)
''         pData(CONST_RATE09_AMT) = pDataReturn(14)
''         pData(CONST_RATE10_AMT) = pDataReturn(15)
''         pData(CONST_RATE11_AMT) = pDataReturn(16)
''         pData(CONST_RATE12_AMT) = pDataReturn(17)
''         pData(CONST_RATE13_AMT) = pDataReturn(18)
''         pData(CONST_RATE14_AMT) = pDataReturn(19)
''         pData(CONST_RATE15_AMT) = pDataReturn(20)
''         pData(CONST_RATE16_AMT) = pDataReturn(21)
''
''         pData(CONST_EQ_MAKE_CODE_TMP) = pDataReturn(2)
''         pData(CONST_RENT_GROUP_CODE_TMP) = pDataReturn(3)
''
''         If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
''            mArray.Add pData
''            sCheckStatus = True
''            'cmdDetailAdd.enabled = False
''         Else
''            mArray2.Add pData
''            sCheckStatus = True
''            'cmdDetail2Add.enabled = False
''         End If
''
''      End If
''
''   Next i
''
''    If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
''       mGridEX.Rebind
''    Else
''      mGridEX2.Rebind
''   End If
''   GetRateRentGroupD = True
'
'End If
'
'
'   ' Have Data In Grid
'   If sCheckStatus Then
'      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
''         fraTab(0).enabled = True
''         Frame1(0).enabled = True
''         cmdDetailAdd.enabled = False
''         cmdDetailEdit.enabled = True
'      Else
'         fraTab(1).enabled = True
'         Frame6.enabled = True
'         cmdDetail2Add.enabled = False
'         cmdDetail2Edit.enabled = True
'      End If
'   'Not Have Data In Grid
'   Else
'      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'         fraTab(0).enabled = True
'         Frame1(0).enabled = True
'         cmdDetailAdd.enabled = True
'         cmdDetailEdit.enabled = False
'      Else
'         fraTab(1).enabled = True
'         Frame6.enabled = True
'         cmdDetail2Add.enabled = True
'         cmdDetail2Edit.enabled = False
'      End If
'   End If
'
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "ExportFileData")
'   Err.Raise gErrhandler.LastErrNo, "ExportFileData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   'If bFromLoad Then mLock.UnlockUI: cmdAdd.SetFocus: bFromLoad = False
   cmdSave.Left = 9000
   cmdCancel.Left = 10380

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
   
   screenMode.Mode = Initial
   screenModeDetail.Mode = Accept
   Call manageButtonHead(screenMode.Mode)
      
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdImportFile.tag = "IMPORT"
   cmdExportFile.tag = "EXPORT"
   cmdCurrentRate.tag = "CURRENT_RATE"
   
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray
   Set mArray3 = New CgrdArray
   
   Set mArrayForUpdate = New CgrdArray
   
   ReDim mRowDataInGridForUpdate(RENT_TYPE_NUM) As String
   
   Call setTab
   Call stbMenuBudgetYear_Click(0)
   
   Call InitGrid
   Call initGrid2
   
   Call mArray3.init(CONST_COL_COUNT)

   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
      .Item(2).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   Call stbMenuBudgetYear.ShowMenu
   
   bFromLoad = True
   
   Call manageObjectHead(Ready)
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageObjectDetail2(screenModeDetail.Mode)
   cmdCurrentRate.Visible = False
   cmdCurrentRate.Enabled = False
   
   mFlagKeyOnly = False
   mRateDohFlag = CONST_RATE_DOH_FLAG_I
   modeSearch = True
   
   Call stbMenuBudgetYear.Click_Tab(0)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   'txtDocNo.SetFocus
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
Dim i As Long
Dim pTmpDesc As String

ReDim mColumnName(CONST_COL_COUNT) As String
Call Grid_Init_Default(GridEX1, False, True, True)

   
   i = 0
   mColumnName(i) = lblDocNo.Caption
   i = i + 1
   
   mColumnName(i) = lblDocDate(1).Caption
   i = i + 1
   
   mColumnName(i) = lblEffDate(2).Caption
   i = i + 1
   
   mColumnName(i) = lblExpDate.Caption
   i = i + 1
   
   mColumnName(i) = "อัตราค่าเช่าใน/นอก"
   i = i + 1
   
   mColumnName(i) = "รหัสเครื่องจักรกล"
   i = i + 1
   
   mColumnName(i) = "รหัสกลุ่มเครื่องจักรกล"
   i = i + 1
   
   'mColumnName(i) = "ชื่อกลุ่มเครื่องจักรกล"
   'i = i + 1
   
   pTmpDesc = "รหัส-กลุ่มเครื่องจักรกล"
   'mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 12, jgexAlignCenter)
   'i = i + 1
      
   pTmpDesc = "ยี่ห้อเครื่องจักรกล"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 15, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "รุ่น"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 15, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "ปี"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 10, jgexAlignCenter)
   i = i + 1
      
   pTmpDesc = "ชื่อกลุ่มเครื่องจักรกล"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 15, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "ประเภทค่าเช่า"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 10, jgexAlignLeft)
   i = i + 1
   
   pTmpDesc = "ช่วงขั้นอัตราค่าเช่า (เดือน)"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 15, jgexAlignRight)
   i = i + 1
   
      
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 8, jgexAlignCenter)
   
   pTmpDesc = "ขั้นที่ 1"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 2"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 3"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 4"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 5"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 6"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 7"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 8"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 9"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 10"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 11"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 12"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 13"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 14"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 15"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 16"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 17"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 18"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 19"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   
   pTmpDesc = "ขั้นที่ 20"
   mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 8, jgexAlignRight)
   i = i + 1
   

m_TotalWidth = 75
   
Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mArrayForUpdate.init(CONST_COL_COUNT)

Call mGridEX.InitObject(GridEX1, mArray, , False)

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True
GridEX1.AllowEdit = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridEX2, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 12, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 15, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 15, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี", 10, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 15, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 10, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงขั้นอัตราค่าเช่า (เดือน)", 15, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 8, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 1", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 2", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 3", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 4", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 5", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 6", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 7", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 8", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 9", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 10", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 11", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 12", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 13", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 14", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 15", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 16", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 17", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 18", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 19", 8, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 20", 8, jgexAlignRight)

m_TotalWidth = 75
   
Call CrateGrid(GridEX2, m_GXColumns, m_TotalWidth)
Call mArray2.init(CONST_COL_COUNT)
Call mGridEX2.InitObject(GridEX2, mArray2, , False)

mGridEX2.AutoSortColumn = False
mGridEX2.NotColumnResize = True
GridEX2.AllowEdit = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   Err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub


Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If DeleteRateEquipModel Then
      mArray.Clear
      mGridEX.Rebind
      mArray2.Clear
      mGridEX2.Rebind
      mRate_id = ""
      mRateID = ""
      mEqMakeCode = ""
      mRentGroupCode = ""
      Call ClearField
      screenMode.Mode = Initial
      screenModeDetail.Mode = Accept
      Call manageObjectHead(screenMode.Mode)
      Call manageButtonHead(screenMode.Mode)
      Call manageObjectDetail(screenModeDetail.Mode)
      Call manageObjectDetail2(screenModeDetail.Mode)
   End If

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


' ***** ปุ่ม แก้ไช (Head) *****
Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   modeIns = False
   
   screenMode.Mode = edit
   Call manageObjectHead(screenMode.Mode)
   Call manageButtonHead(screenMode.Mode)
   
   If GridEX1.ItemCount > 0 Then
      Call manageObjectDetail(Ready)
      mFlagAddDataInGrid = False
   Else
      Call manageObjectDetail(Initial)
      mFlagAddDataInGrid = True
   End If

   If GridEX2.ItemCount > 0 Then
      Call manageObjectDetail2(Ready)
      mFlagAddDataInGrid2 = False
   Else
      Call manageObjectDetail2(Initial)
      mFlagAddDataInGrid2 = True
   End If

   modeSearch = False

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


' ***** ปุ่ม เพิ่ม (Head) *****
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   modeIns = True
   
   mFlagAddDataInGrid = True
   mFlagAddDataInGrid2 = True
   screenMode.Mode = Add
   screenModeDetail.Mode = Initial
   
   Call ClearField
   
      '--- Clear Grid
   mArray.Clear
   mGridEX.Rebind
   mArray2.Clear
   mGridEX2.Rebind
    
    mRate_id = ""
    mRateID = ""
    mEqMakeCode = ""
    mRentGroupCode = ""
   
   Call manageButtonHead(screenMode.Mode)
   Call manageObjectHead(screenMode.Mode)
   Call manageObjectDetail(screenModeDetail.Mode)
   Call manageObjectDetail2(screenModeDetail.Mode)
   
   cmdCurrentRate.Visible = True
   cmdCurrentRate.Enabled = True
   modeSearch = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   txtDocNo.SetFocus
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
   
   If screenMode.Mode = Add Then
      screenMode.Mode = Initial
      Call ClearField
      Call manageObjectHead(Ready)
      Call manageButtonHead(Initial)
      Call manageObjectDetail(Accept)
      Call manageObjectDetail2(Accept)
   Else
      txtDocNo.Text = mDocNoOld
      screenMode.Mode = Ready
      Call ClearField_NonClear_Docno
      Call GetData
      Call manageObjectHead(Ready)
      Call manageButtonHead(Ready)
      Call manageObjectDetail(Accept)
      Call manageObjectDetail2(Accept)
   End If

   
   cmdCurrentRate.Visible = False
   cmdCurrentRate.Enabled = False
   stbMenuBudgetYear.Enabled = True
   'txtDocNo.SetFocus
   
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



' ***** ปุ่มเพิ่ม Detail *****
Private Sub cmdDetailAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   modeSearch = False
   
   If myCmdDetailAdd Then
      If GetListForInsertInGrid Then
         screenModeDetail.Mode = Ready
         Call manageObjectDetail(screenModeDetail.Mode)
         'Call manageObjectDetail2(Accept)
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function myCmdDetailAdd() As Boolean
On Error GoTo ErrHandle
   Dim frm As frmEMSS256_2

   myCmdDetailAdd = False
   Set frm = New frmEMSS256_2
   Load frm
   frm.show vbModal
   
   If Not frm.IsInSide Then
      mEqTypeCode = frm.gEQ_TYPE_CODE
      mRentGroupCode = frm.gRENT_GROUP_CODE
      mEqMakeCode = frm.gEQ_MAKE_CODE
      mEqModelCode = frm.gEQ_MODEL_CODE
      mEqYyyy = frm.gEQ_YYYY

      myCmdDetailAdd = True
   End If
   
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "myCmdDetailAdd")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function



Private Function ValidateDup(makeCode As String, makeName As String, _
                              modelCode As String, modelName As String, _
                              eqYYYY As String, _
                              rentGroupCode As String, eqTypeCode As String _
                              ) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim gArray As CgrdArray
ValidateDup = False

   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
      Set gArray = mArray
   ElseIf mRateDohFlag = CONST_RATE_DOH_FLAG_O Then
      Set gArray = mArray2
   End If
      
      
      
   For i = 1 To gArray.ItemCount
      If makeName = gArray(i, CONST_NAME) And _
         eqTypeCode & "-" & rentGroupCode = gArray(i, CONST_CODE) And _
         modelName = gArray(i, CONST_EQ_MODEL_NAME) And _
         eqYYYY = gArray(i, CONST_EQ_YYYY) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, " รหัส-กลุ่มเครื่องจักรกล" & _
                        eqTypeCode & "-" & rentGroupCode & _
                        " ยี่ห้อ " & makeName & " รุ่น" & modelName & " ปี ค.ศ.ที่ผลิต " & eqYYYY), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Next i
ValidateDup = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDup")
   Err.Raise gErrhandler.LastErrNo, "ValidateDup", gErrhandler.LastErrMsg
End Function


Private Function GetListForInsertInGrid() As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim cls As clsPipeData


Dim pEqtypeCode As String
Dim pRentGroupCode As String
Dim pTmpEqTypeCode As String
Dim pTmpRentGroupCode As String
Dim pTmpEqModelCode As String
Dim pTmpEqYyyy As String
Dim pEqMakeCode As String
Dim pEqMakeName As String
Dim pEqModelCode As String
Dim pEqModelName As String
Dim pEqYyyy As String

Dim pTmpRate01 As String
Dim pTmpRate02 As String
Dim pTmpRate03 As String
Dim pTmpRate04 As String
Dim pTmpRate05 As String
Dim pTmpRate06 As String
Dim pTmpRate07 As String
Dim pTmpRate08 As String
Dim pTmpRate09 As String
Dim pTmpRate10 As String

Dim pTmpRate11 As String
Dim pTmpRate12 As String
Dim pTmpRate13 As String
Dim pTmpRate14 As String
Dim pTmpRate15 As String
Dim pTmpRate16 As String
Dim pTmpRate17 As String
Dim pTmpRate18 As String
Dim pTmpRate19 As String
Dim pTmpRate20 As String

Dim pCheckStatus As Boolean

Dim i As Long

   pTmpEqTypeCode = ""
   pTmpRentGroupCode = ""
   pEqMakeName = ""
   pCheckStatus = False

   GetListForInsertInGrid = False
   
   If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
      If mFlagAddDataInGrid Then
         mArray.Clear
      End If
   Else
      If mFlagAddDataInGrid2 Then
         mArray2.Clear
      End If
   End If
   
   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", mEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", mRentGroupCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MAKE_CODE", mEqMakeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_MODEL_CODE", mEqModelCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_YYYY", mEqYyyy) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_LstRateEquipModelD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then
      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
         mArray.Clear
         mGridEX.Rebind
      Else
         mArray2.Clear
         mGridEX2.Rebind
      End If
      GoTo BEFORE_EXIT
   End If

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   
   If lngRowCount < 1 Then GoTo BEFORE_EXIT
   
   'ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_SER_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_SER_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_SER_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(CONST_SER_RENT_TYPE_CODE, "RENT_TYPE_CODE")
   Call cls.SetValue(CONST_SER_RENT_TYPE_NAME, "RENT_TYPE_NAME")
   Call cls.SetValue(CONST_SER_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_SER_MONTH_RATE_STEP, "MONTH_RATE_STEP")
   Call cls.SetValue(CONST_SER_EQ_MAKE_CODE, "EQ_MAKE_CODE")
   Call cls.SetValue(CONST_SER_EQ_MAKE_NAME, "EQ_MAKE_NAME")
   Call cls.SetValue(CONST_SER_EQ_MODEL_CODE, "EQ_MODEL_CODE")
   Call cls.SetValue(CONST_SER_EQ_MODEL_NAME, "EQ_MODEL_NAME")
   Call cls.SetValue(CONST_SER_EQ_YYYY, "EQ_YYYY")
   Call cls.SetValue(CONST_SER_RATE01_AMT, "RATE01_AMT")
   Call cls.SetValue(CONST_SER_RATE02_AMT, "RATE02_AMT")
   Call cls.SetValue(CONST_SER_RATE03_AMT, "RATE03_AMT")
   Call cls.SetValue(CONST_SER_RATE04_AMT, "RATE04_AMT")
   Call cls.SetValue(CONST_SER_RATE05_AMT, "RATE05_AMT")
   Call cls.SetValue(CONST_SER_RATE06_AMT, "RATE06_AMT")
   Call cls.SetValue(CONST_SER_RATE07_AMT, "RATE07_AMT")
   Call cls.SetValue(CONST_SER_RATE08_AMT, "RATE08_AMT")
   Call cls.SetValue(CONST_SER_RATE09_AMT, "RATE09_AMT")
   Call cls.SetValue(CONST_SER_RATE10_AMT, "RATE10_AMT")
   Call cls.SetValue(CONST_SER_RATE11_AMT, "RATE11_AMT")
   Call cls.SetValue(CONST_SER_RATE12_AMT, "RATE12_AMT")
   Call cls.SetValue(CONST_SER_RATE13_AMT, "RATE13_AMT")
   Call cls.SetValue(CONST_SER_RATE14_AMT, "RATE14_AMT")
   Call cls.SetValue(CONST_SER_RATE15_AMT, "RATE15_AMT")
   Call cls.SetValue(CONST_SER_RATE16_AMT, "RATE16_AMT")
   Call cls.SetValue(CONST_SER_RATE17_AMT, "RATE17_AMT")
   Call cls.SetValue(CONST_SER_RATE18_AMT, "RATE18_AMT")
   Call cls.SetValue(CONST_SER_RATE19_AMT, "RATE19_AMT")
   Call cls.SetValue(CONST_SER_RATE20_AMT, "RATE20_AMT")
   

   For i = 0 To lngRowCount - 1
      pEqMakeCode = cls.GetValue(CONST_SER_EQ_MAKE_CODE)
      pEqMakeName = cls.GetValue(CONST_SER_EQ_MAKE_NAME)
      pEqModelCode = cls.GetValue(CONST_SER_EQ_MODEL_CODE)
      pEqModelName = cls.GetValue(CONST_SER_EQ_MODEL_NAME)
      pEqYyyy = cls.GetValue(CONST_SER_EQ_YYYY)
      pRentGroupCode = cls.GetValue(CONST_SER_RENT_GROUP_CODE)
      pEqtypeCode = cls.GetValue(CONST_SER_EQ_TYPE_CODE)
      If i = 0 Then
         If Not ValidateDup(pEqMakeCode, pEqMakeName, pEqModelCode, pEqModelName, pEqYyyy, pRentGroupCode, pEqtypeCode) Then GoTo BEFORE_EXIT
      End If
      
      If pEqtypeCode <> pTmpEqTypeCode Or pRentGroupCode <> pTmpRentGroupCode Or pEqModelCode <> pTmpEqModelCode Or pEqYyyy <> pTmpEqYyyy Then
         pData(CONST_CODE) = pEqtypeCode & "-" & pRentGroupCode
         pData(CONST_NAME) = pEqMakeName
         pData(CONST_EQ_MODEL_NAME) = pEqModelName
         pData(CONST_EQ_YYYY) = pEqYyyy
         
         pTmpEqTypeCode = pEqtypeCode
         pTmpRentGroupCode = pRentGroupCode
         pTmpEqModelCode = pEqModelCode
         pTmpEqYyyy = pEqYyyy
      Else
         pData(CONST_CODE) = ""
         pData(CONST_NAME) = ""
         pData(CONST_EQ_MODEL_NAME) = ""
         pData(CONST_EQ_YYYY) = ""
      End If
      
      pData(CONST_RENT_GROUP_NAME) = cls.GetValue(CONST_SER_RENT_GROUP_NAME)
      pData(CONST_RENT_TYPE_NAME) = cls.GetValue(CONST_SER_RENT_TYPE_NAME)
      pData(CONST_MONTH_RATE_STEP) = cls.GetValue(CONST_SER_MONTH_RATE_STEP)
      

      pTmpRate01 = cls.GetValue(CONST_SER_RATE01_AMT)
      pTmpRate02 = cls.GetValue(CONST_SER_RATE02_AMT)
      pTmpRate03 = cls.GetValue(CONST_SER_RATE03_AMT)
      pTmpRate04 = cls.GetValue(CONST_SER_RATE04_AMT)
      pTmpRate05 = cls.GetValue(CONST_SER_RATE05_AMT)
      pTmpRate06 = cls.GetValue(CONST_SER_RATE06_AMT)
      pTmpRate07 = cls.GetValue(CONST_SER_RATE07_AMT)
      pTmpRate08 = cls.GetValue(CONST_SER_RATE08_AMT)
      pTmpRate09 = cls.GetValue(CONST_SER_RATE09_AMT)
      pTmpRate10 = cls.GetValue(CONST_SER_RATE10_AMT)
      pTmpRate11 = cls.GetValue(CONST_SER_RATE11_AMT)
      pTmpRate12 = cls.GetValue(CONST_SER_RATE12_AMT)
      pTmpRate13 = cls.GetValue(CONST_SER_RATE13_AMT)
      pTmpRate14 = cls.GetValue(CONST_SER_RATE14_AMT)
      pTmpRate15 = cls.GetValue(CONST_SER_RATE15_AMT)
      pTmpRate16 = cls.GetValue(CONST_SER_RATE16_AMT)
      pTmpRate17 = cls.GetValue(CONST_SER_RATE17_AMT)
      pTmpRate18 = cls.GetValue(CONST_SER_RATE18_AMT)
      pTmpRate19 = cls.GetValue(CONST_SER_RATE19_AMT)
      pTmpRate20 = cls.GetValue(CONST_SER_RATE20_AMT)
      
      If val(pTmpRate01) + val(pTmpRate02) + val(pTmpRate03) + val(pTmpRate04) + val(pTmpRate05) _
          + val(pTmpRate06) + val(pTmpRate07) + val(pTmpRate08) + val(pTmpRate09) + val(pTmpRate10) _
          + val(pTmpRate11) + val(pTmpRate12) + val(pTmpRate13) + val(pTmpRate14) + val(pTmpRate15) _
          + val(pTmpRate16) + val(pTmpRate17) + val(pTmpRate18) + val(pTmpRate19) + val(pTmpRate20) = 0 Then
      
         pData(CONST_DETAIL) = "ยังไม่มี"
      
      Else
          pData(CONST_DETAIL) = ""
      End If
      
      
      If pTmpRate01 = "0" Then
         pTmpRate01 = ""
      End If
      pData(CONST_RATE01_AMT) = pTmpRate01

      If pTmpRate02 = "0" Then
         pTmpRate02 = ""
      End If
      pData(CONST_RATE02_AMT) = pTmpRate02
      
      If pTmpRate03 = "0" Then
         pTmpRate03 = ""
      End If
      pData(CONST_RATE03_AMT) = pTmpRate03
      
      If pTmpRate04 = "0" Then
         pTmpRate04 = ""
      End If
      pData(CONST_RATE04_AMT) = pTmpRate04
   
      If pTmpRate05 = "0" Then
         pTmpRate05 = ""
      End If
      pData(CONST_RATE05_AMT) = pTmpRate05
      
      If pTmpRate06 = "0" Then
         pTmpRate06 = ""
      End If
      pData(CONST_RATE06_AMT) = pTmpRate06
      
      If pTmpRate07 = "0" Then
         pTmpRate07 = ""
      End If
      pData(CONST_RATE07_AMT) = pTmpRate07
      
      If pTmpRate08 = "0" Then
         pTmpRate08 = ""
      End If
      pData(CONST_RATE08_AMT) = pTmpRate08
      
      If pTmpRate09 = "0" Then
         pTmpRate09 = ""
      End If
      pData(CONST_RATE09_AMT) = pTmpRate09
      
      If pTmpRate10 = "0" Then
         pTmpRate10 = ""
      End If
      pData(CONST_RATE10_AMT) = pTmpRate10
      
      If pTmpRate11 = "0" Then
         pTmpRate11 = ""
      End If
      pData(CONST_RATE11_AMT) = pTmpRate11
      
      If pTmpRate12 = "0" Then
         pTmpRate12 = ""
      End If
      pData(CONST_RATE12_AMT) = pTmpRate12

      If pTmpRate13 = "0" Then
         pTmpRate13 = ""
      End If
      pData(CONST_RATE13_AMT) = pTmpRate13
      
      If pTmpRate14 = "0" Then
         pTmpRate14 = ""
      End If
      pData(CONST_RATE14_AMT) = pTmpRate14
      
      If pTmpRate15 = "0" Then
         pTmpRate15 = ""
      End If
      pData(CONST_RATE15_AMT) = pTmpRate15
      
      If pTmpRate16 = "0" Then
         pTmpRate16 = ""
      End If
      pData(CONST_RATE16_AMT) = pTmpRate16
      
      If pTmpRate17 = "0" Then
         pTmpRate17 = ""
      End If
      pData(CONST_RATE17_AMT) = pTmpRate17
      
      If pTmpRate18 = "0" Then
         pTmpRate18 = ""
      End If
      pData(CONST_RATE18_AMT) = pTmpRate18
      
      If pTmpRate19 = "0" Then
         pTmpRate19 = ""
      End If
      pData(CONST_RATE19_AMT) = pTmpRate19
      
      If pTmpRate20 = "0" Then
         pTmpRate20 = ""
      End If
      pData(CONST_RATE20_AMT) = pTmpRate20
      
      pData(CONST_TMP_EQ_TYPE_CODE) = pEqtypeCode
      pData(CONST_TMP_RENT_GROUP_CODE) = pRentGroupCode
      pData(CONST_TMP_RENT_TYPE_CODE) = cls.GetValue(CONST_SER_RENT_TYPE_CODE)
      pData(CONST_TMP_EQ_MAKE_CODE) = pEqMakeCode
      pData(CONST_TMP_EQ_MAKE_NAME) = pEqMakeName
      pData(CONST_TMP_EQ_MODEL_CODE) = pEqModelCode
      pData(CONST_TMP_EQ_YYYY) = pEqYyyy
      
      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
         mArray.Add pData
         If mFlagAddDataInGrid Then
            mFlagAddDataInGrid = False
         End If
      ElseIf mRateDohFlag = CONST_RATE_DOH_FLAG_O Then
         mArray2.Add pData
         If mFlagAddDataInGrid2 Then
            mFlagAddDataInGrid2 = False
         End If
      End If
      
   Next i
   
   If modeSearch Then
      mGridEX.Rebind
      mGridEX2.Rebind
      GetListForInsertInGrid = True
      modeSearch = False
   Else
      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
         mGridEX.Rebind
      Else
         mGridEX2.Rebind
      End If
      GetListForInsertInGrid = True
   End If
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetListForInsertInGrid")
   Err.Raise gErrhandler.LastErrNo, "GetListForInsertInGrid", gErrhandler.LastErrMsg
End Function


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

' ***** ปุ่ม Lookup เลขที่หนังสืออนุมัติ *****
Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not myCmdSearchDocNo_Click Then GoTo BEFORE_EXIT
   
   Call GetData
 
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function myCmdSearchDocNo_Click() As Boolean
On Error GoTo ErrHandle
   Dim frm As frmEMSS256_1

   myCmdSearchDocNo_Click = False

   Set frm = New frmEMSS256_1
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      mRate_id = ""
      mRateID = ""
      mEqMakeCode = ""
      mRentGroupCode = ""
      mEqTypeCode = ""
      mEqModelCode = ""
      
      mRate_id = frm.gRATE_ID
      txtDocNo.Text = frm.gDOC_NO
      mskDate(0).Text = IIf(frm.gDOC_DATE = "", gConstMskDate, frm.gDOC_DATE)
      mskDate(1).Text = IIf(frm.gEFF_DATE = "", gConstMskDate, frm.gEFF_DATE)
      mskDate(2).Text = IIf(frm.gEXP_DATE = "", gConstMskDate, frm.gEXP_DATE)
      txtRemark.Text = frm.gREMARK
      txtCreateUser.Text = frm.gCREATE_USER
      txtCreateDate.Text = frm.gCREATE_DATETIME
      txtUpdateUser.Text = frm.gUPDATE_USER
      txtUpdateDate.Text = frm.gUPDATE_DATETIME
      mTmpEffDateForCheck = Trim$(mskDate(1).Text)
      mFlagButtonCancel = True
      'Call ListData_GenRate
   Else
      Unload frm
      GoTo BEFORE_EXIT
   End If

   Unload frm
   
   myCmdSearchDocNo_Click = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDocNo_Click")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function


Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listIndex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Or obj.Name = mskDate(2).Name Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   ClearGrid
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub ClearField_NonClear_Docno()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.Name <> txtDocNo.Name Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listIndex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = "__/__/____"
         End If
      End If
   Next
   Call ClearGrid
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Docno")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Docno", gErrhandler.LastErrMsg
End Sub

Private Function ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
   If mArray2.ItemCount > 0 Then
      mArray2.Clear
      mGridEX2.Rebind
   End If
   
   mArray3.Clear
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function

' ***** ปุ่ม ออก *****
Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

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

' ***** ปุ่ม บันทึก (Head) *****
Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Dim pTmpRateDohFlag As String
   Dim pTmpFlag As String
   Dim pTmpEffDateKeyNew As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   pTmpFlag = True
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   pTmpRateDohFlag = mRateDohFlag
   
   ' *************************** Add Data ในกรม *************************
   If screenMode.Mode = Add Then
      ' -- Insert
      If InsertRateEquipModel Then
         Call GetData
         modeSearch = True
      Else
         modeSearch = False
         GoTo BEFORE_EXIT
      End If
      cmdCurrentRate.Visible = False
      cmdCurrentRate.Enabled = False
   Else
      If UpdateRateEquipModel Then
         'If Not UpdateRateEquipModelD Then GoTo BEFORE_EXIT
         Call GetData
         modeSearch = True
      Else
         modeSearch = False
         GoTo BEFORE_EXIT
      End If
   End If

   
   mRateDohFlag = pTmpRateDohFlag
   
   If pTmpFlag Then
      If screenMode.Mode = Add Then
         screenMode.Mode = Ready
         screenModeDetail.Mode = Accept
         Call manageObjectHead(screenMode.Mode)
         Call manageButtonHead(screenMode.Mode)
         Call manageObjectDetail(screenModeDetail.Mode)
         Call manageObjectDetail2(screenModeDetail.Mode)
         cmdCurrentRate.Visible = False
         cmdCurrentRate.Enabled = False
      Else
         screenMode.Mode = Ready
         screenModeDetail.Mode = Accept
         Call manageObjectHead(screenMode.Mode)
         Call manageButtonHead(screenMode.Mode)
         Call manageObjectDetail(screenModeDetail.Mode)
         Call manageObjectDetail2(screenModeDetail.Mode)
      End If
   End If

   stbMenuBudgetYear.Enabled = True
 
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


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   ValidateData = False
   
   If screenMode.Mode = edit Then
      If mRate_id = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), lblDocNo.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0) = gConstMskDate Or mskDate(0) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocDate(1).Caption), lblDocDate(1).Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(0), True, , lblDocDate(1).Caption, True, False) Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1) = gConstMskDate Or mskDate(1) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEffDate(2).Caption), lblEffDate(2).Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(1), True, , lblEffDate(2).Caption, True, False) Then
      mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, lblDocDate(1).Caption, lblEffDate(2).Caption, False) Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If


   If Not Validate_Date(mskDate(2).Text, False, , lblExpDate.Caption, , False) Then
      mLock.UnlockUI
      mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateDateFromTo(mskDate(1).Text, mskDate(2).Text, lblEffDate(2).Caption, lblExpDate.Caption, False) Then
      mLock.UnlockUI: If mskDate(2).Enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   If GridEX1.ItemCount < 1 And GridEX2.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbMenuBudgetYear.Click_Tab (0)
      cmdDetailAdd.SetFocus
      GoTo BEFORE_EXIT
   End If


   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


' *************************** Function Insert  ***************************
Private Function InsertRateEquipModel() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   
   InsertRateEquipModel = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSASc, "E2_InsRateEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check Data Return
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   
   mRateID = SASDGetValue(gSASc, rcode, "RATE_ID")
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)

   InsertRateEquipModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertRateEquipModel")
   Err.Raise gErrhandler.LastErrNo, "InsertRateEquipModel", gErrhandler.LastErrMsg
End Function


' *************************** Function Update  ***************************
Private Function UpdateRateEquipModelD() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   
   UpdateRateEquipModelD = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSASc, "E2_UpdRateEquipModelD", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   UpdateRateEquipModelD = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRateEquipModelD")
   Err.Raise gErrhandler.LastErrNo, "UpdateRateEquipModelD", gErrhandler.LastErrMsg
End Function


Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sFLAG_CURRENT As String
   Dim pFlagAppr As String
   Dim i As Long
   Dim count As Long
   Input_InsVarData = False

   ' *********************************** Input Head **************************************
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EXP_DATE", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RATE_ID", mRateID) Then GoTo BEFORE_EXIT

   ' *********************************** End Input Head **************************************

   
   ' *********************************** Input Detail In Grid ****************************************
   Dim pRateDohFlag As String: Dim pRentTypeCode As String
   Dim pRentTypeName As String: Dim pEqtypeCode As String: Dim pRentGroupCode As String
   Dim pEqMakeCode As String: Dim pEqMakeName As String: Dim pEqModelCode As String
   Dim pEqModelName As String: Dim pEqYyyy As String: Dim pRate01Amt As String
   Dim pRate02Amt As String: Dim pRate03Amt As String: Dim pRate04Amt As String
   Dim pRate05Amt As String: Dim pRate06Amt As String:   Dim pRate07Amt As String
   Dim pRate08Amt As String:   Dim pRate09Amt As String:   Dim pRate10Amt As String
   Dim pRate11Amt As String:   Dim pRate12Amt As String:   Dim pRate13Amt As String
   Dim pRate14Amt As String:   Dim pRate15Amt As String:   Dim pRate16Amt As String
   Dim pRate17Amt As String:   Dim pRate18Amt As String:   Dim pRate19Amt As String
   Dim pRate20Amt As String
   Dim stepFlag As String
   count = 0
   
   If Not SASDAddVar(gSASc, pSASD, "RATE_ID", mRateID) Then GoTo BEFORE_EXIT
   
   'Rate In DOH
   For i = 1 To mArray.ItemCount
      pRentTypeCode = mArray(i, CONST_TMP_RENT_TYPE_CODE):      pEqMakeCode = mArray(i, CONST_TMP_EQ_MAKE_CODE)
      pEqMakeName = mArray(i, CONST_TMP_EQ_MAKE_NAME):      pRentGroupCode = mArray(i, CONST_TMP_RENT_GROUP_CODE)
      pEqtypeCode = mArray(i, CONST_TMP_EQ_TYPE_CODE):      pEqYyyy = mArray(i, CONST_TMP_EQ_YYYY)
      pEqModelCode = mArray(i, CONST_TMP_EQ_MODEL_CODE):      pEqModelName = mArray(i, CONST_EQ_MODEL_NAME)
      
      pRate01Amt = UnFormat_Number(mArray(i, CONST_RATE01_AMT)):       pRate02Amt = UnFormat_Number(mArray(i, CONST_RATE02_AMT))
      pRate03Amt = UnFormat_Number(mArray(i, CONST_RATE03_AMT)):       pRate04Amt = UnFormat_Number(mArray(i, CONST_RATE04_AMT))
      pRate05Amt = UnFormat_Number(mArray(i, CONST_RATE05_AMT)):       pRate06Amt = UnFormat_Number(mArray(i, CONST_RATE06_AMT))
      pRate07Amt = UnFormat_Number(mArray(i, CONST_RATE07_AMT)):       pRate08Amt = UnFormat_Number(mArray(i, CONST_RATE08_AMT))
      pRate09Amt = UnFormat_Number(mArray(i, CONST_RATE09_AMT)):       pRate10Amt = UnFormat_Number(mArray(i, CONST_RATE10_AMT))
      pRate11Amt = UnFormat_Number(mArray(i, CONST_RATE11_AMT)):       pRate12Amt = UnFormat_Number(mArray(i, CONST_RATE12_AMT))
      pRate13Amt = UnFormat_Number(mArray(i, CONST_RATE13_AMT)):       pRate14Amt = UnFormat_Number(mArray(i, CONST_RATE14_AMT))
      pRate15Amt = UnFormat_Number(mArray(i, CONST_RATE15_AMT)):       pRate16Amt = UnFormat_Number(mArray(i, CONST_RATE16_AMT))
      pRate17Amt = UnFormat_Number(mArray(i, CONST_RATE17_AMT)):       pRate18Amt = UnFormat_Number(mArray(i, CONST_RATE18_AMT))
      pRate19Amt = UnFormat_Number(mArray(i, CONST_RATE19_AMT)):       pRate20Amt = UnFormat_Number(mArray(i, CONST_RATE20_AMT))
      
      pRentTypeName = mArray(i, CONST_RENT_TYPE_NAME)
      If mArray(i, CONST_DETAIL) = "" Then
         stepFlag = "Y"
      Else
         stepFlag = "N"
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "STEP_FLAG", stepFlag, count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_TYPE_NAME", Trim$(pRentTypeName), count) Then GoTo BEFORE_EXIT
     
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_DOH_FLAG", CONST_RATE_DOH_FLAG_I, count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_TYPE_CODE", Trim$(pRentTypeCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MAKE_CODE", Trim$(pEqMakeCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_GROUP_CODE", Trim$(pRentGroupCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MODEL_CODE", Trim$(pEqModelCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_YYYY", Trim$(pEqYyyy), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE01_AMT", Trim$(pRate01Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE02_AMT", Trim$(pRate02Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE03_AMT", Trim$(pRate03Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE04_AMT", Trim$(pRate04Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE05_AMT", Trim$(pRate05Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE06_AMT", Trim$(pRate06Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE07_AMT", Trim$(pRate07Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE08_AMT", Trim$(pRate08Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE09_AMT", Trim$(pRate09Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE10_AMT", Trim$(pRate10Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE11_AMT", Trim$(pRate11Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE12_AMT", Trim$(pRate12Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE13_AMT", Trim$(pRate13Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE14_AMT", Trim$(pRate14Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE15_AMT", Trim$(pRate15Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE16_AMT", Trim$(pRate16Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE17_AMT", Trim$(pRate17Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE18_AMT", Trim$(pRate18Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE19_AMT", Trim$(pRate19Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE20_AMT", Trim$(pRate20Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", Trim$(pEqtypeCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "START_DATE", DateDMY2YMD(mskDate(1).Text), count) Then GoTo BEFORE_EXIT
      count = count + 1
   Next i

   'Rate Out DOH
   For i = 1 To mArray2.ItemCount
      pRentTypeCode = mArray2(i, CONST_TMP_RENT_TYPE_CODE)
      pEqtypeCode = mArray2(i, CONST_TMP_EQ_TYPE_CODE)
      pRentGroupCode = mArray2(i, CONST_TMP_RENT_GROUP_CODE)
      pEqModelCode = mArray2(i, CONST_TMP_EQ_MODEL_CODE)
      pEqYyyy = mArray2(i, CONST_TMP_EQ_YYYY)
      pRate01Amt = UnFormat_Number(mArray2(i, CONST_RATE01_AMT))

      pRate02Amt = UnFormat_Number(mArray2(i, CONST_RATE02_AMT)):       pRate03Amt = UnFormat_Number(mArray2(i, CONST_RATE03_AMT))
      pRate04Amt = UnFormat_Number(mArray2(i, CONST_RATE04_AMT)):       pRate05Amt = UnFormat_Number(mArray2(i, CONST_RATE05_AMT))
      pRate06Amt = UnFormat_Number(mArray2(i, CONST_RATE06_AMT)):       pRate07Amt = UnFormat_Number(mArray2(i, CONST_RATE07_AMT))
      pRate08Amt = UnFormat_Number(mArray2(i, CONST_RATE08_AMT)):       pRate09Amt = UnFormat_Number(mArray2(i, CONST_RATE09_AMT))
      pRate10Amt = UnFormat_Number(mArray2(i, CONST_RATE10_AMT)):       pRate11Amt = UnFormat_Number(mArray2(i, CONST_RATE11_AMT))
      pRate12Amt = UnFormat_Number(mArray2(i, CONST_RATE12_AMT)):       pRate13Amt = UnFormat_Number(mArray2(i, CONST_RATE13_AMT))
      pRate14Amt = UnFormat_Number(mArray2(i, CONST_RATE14_AMT)):       pRate15Amt = UnFormat_Number(mArray2(i, CONST_RATE15_AMT))
      pRate16Amt = UnFormat_Number(mArray2(i, CONST_RATE16_AMT)):       pRate17Amt = UnFormat_Number(mArray2(i, CONST_RATE17_AMT))
      pRate18Amt = UnFormat_Number(mArray2(i, CONST_RATE18_AMT)):       pRate19Amt = UnFormat_Number(mArray2(i, CONST_RATE19_AMT))
      pRate20Amt = UnFormat_Number(mArray2(i, CONST_RATE20_AMT)):       pEqMakeCode = mArray2(i, CONST_TMP_EQ_MAKE_CODE)
      pEqMakeName = mArray2(i, CONST_TMP_EQ_MAKE_NAME):      pEqModelName = mArray2(i, CONST_EQ_MODEL_NAME)
      
      
      pRentTypeName = mArray2(i, CONST_RENT_TYPE_NAME)
      If mArray2(i, CONST_DETAIL) = "" Then
         stepFlag = "Y"
      Else
         stepFlag = "N"
      End If
      If Not SASDAddVar_Array(gSASc, pSASD, "STEP_FLAG", stepFlag, count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_TYPE_NAME", Trim$(pRentTypeName), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_DOH_FLAG", CONST_RATE_DOH_FLAG_O, count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_TYPE_CODE", Trim$(pRentTypeCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", Trim$(pEqtypeCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_GROUP_CODE", Trim$(pRentGroupCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MODEL_CODE", Trim$(pEqModelCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_YYYY", Trim$(pEqYyyy), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE01_AMT", Trim$(pRate01Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE02_AMT", Trim$(pRate02Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE03_AMT", Trim$(pRate03Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE04_AMT", Trim$(pRate04Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE05_AMT", Trim$(pRate05Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE06_AMT", Trim$(pRate06Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE07_AMT", Trim$(pRate07Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE08_AMT", Trim$(pRate08Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE09_AMT", Trim$(pRate09Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE10_AMT", Trim$(pRate10Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE11_AMT", Trim$(pRate11Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE12_AMT", Trim$(pRate12Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE13_AMT", Trim$(pRate13Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE14_AMT", Trim$(pRate14Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE15_AMT", Trim$(pRate15Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE16_AMT", Trim$(pRate16Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE17_AMT", Trim$(pRate17Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE18_AMT", Trim$(pRate18Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE19_AMT", Trim$(pRate19Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE20_AMT", Trim$(pRate20Amt), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MAKE_CODE", Trim$(pEqMakeCode), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MAKE_NAME", Trim$(pEqMakeName), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_MODEL_NAME", Trim$(pEqModelName), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "START_DATE", DateDMY2YMD(mskDate(1).Text), count) Then GoTo BEFORE_EXIT
      count = count + 1
   Next i
 
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", count) Then GoTo BEFORE_EXIT
   mFlagInsertDataGroup2 = False

   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function


'******************************** Function Insert Detail *********************************
Private Function InsertRateEquipModelD() As Boolean
On Error GoTo ErrHandle

   'InsertServiceTable = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim lngCode As Long
   Dim lngRowCount As Long
   
   Dim strDetailType As String
   Dim strServiceDesc As String
   Dim strStatus As String
   
   Dim strEngineerID As String
   Dim strCardID As String
   Dim strFirstName As String
   Dim strLastName As String
   Dim strManHour As String
   Dim strUnitCost As String

   
   strServiceName = "E2_InsRateEquipModelD"
   
   lngSin = gSASc.SASDAlloc
   InsertRateEquipModelD = False
   
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "RATE_ID", mRate_id) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_MAKE_CODE", mEqMakeCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RENT_GROUP_CODE_FROM", mRentGroupCodeFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RENT_GROUP_CODE_TO", mRentGroupCodeTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RATE_DOH_FLAG", mRateDohFlag) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_NAME", gUser.ORG_NAME) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CENTER", gUser.Org_Center) Then
      GoTo BEFORE_EXIT
   End If
      

  If Not SASDAddVar(gSASc, lngSin, "ROWS", lngRowCount) Then
    GoTo BEFORE_EXIT
  End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout, lngCode) Then
      GoTo BEFORE_EXIT
   End If
   
   'mServiceTableID = gSASc.SASDGetValue(lngSout, "SERVICE_TABLE_ID")
   
   'InsertServiceTable = True
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   InsertRateEquipModelD = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertRateEquipModelD")
   Err.Raise gErrhandler.LastErrNo, "InsertRateEquipModelD", gErrhandler.LastErrMsg
End Function


Private Function GetRateEquipModelD() As Boolean
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pData() As String
   Dim sDOC_NO As String, sDoc_no_like As String
   Dim sDOH_ID As String
   Dim sDateFrom As String
   Dim sDateTo As String
   Dim sFormat As String
   Dim pDataReturn() As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim RowCount As Long


   Dim pRateDID As String
   Dim pRateDohFlag As String
   Dim pRentTypeCode As String
   Dim pEqtypeCode As String
   Dim pEqMakeCode As String
   Dim pRentGroupCode As String
   Dim pRentGroupName As String
   Dim pRentTypeName As String
   Dim pEqMakeName As String
   Dim pEqModelCode As String
   Dim pEqModelName As String
   Dim pEqModeName As String
   Dim pEqYyyy As String
   Dim pRate01Amt As String
   Dim pRate02Amt As String
   Dim pRate03Amt As String
   Dim pRate04Amt As String
   Dim pRate05Amt As String
   Dim pRate06Amt As String
   Dim pRate07Amt As String
   Dim pRate08Amt As String
   Dim pRate09Amt As String
   Dim pRate10Amt As String
   Dim pRate11Amt As String
   Dim pRate12Amt As String
   Dim pRate13Amt As String
   Dim pRate14Amt As String
   Dim pRate15Amt As String
   Dim pRate16Amt As String
   Dim pRate17Amt As String
   Dim pRate18Amt As String
   Dim pRate19Amt As String
   Dim pRate20Amt As String
   Dim pMonthRateStep As String
   Dim pOrderNo As String

   Dim pEqMakeCodeOld As String
   Dim pEqTypeCodeOld As String
   Dim pRentGroupCodeOld As String
   Dim pEqModelCodeOld As String
   Dim pEqYyyyOld As String
   Dim pRateDohFlagold As String
   Dim cls As clsPipeData
   Dim sTmp1 As String
   Dim sTmp2 As String
   Dim sCheckStatus As Boolean
   Dim i As Long

   sTmp1 = ""
   sTmp2 = ""
   sCheckStatus = False

   GetRateEquipModelD = False
   
   mArray.Clear

   mArray2.Clear
   
   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT
   End If

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_GetRateEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , TITLE_NAME) Then
   
      mArray.Clear
      mGridEX.Rebind
      mFlagKeyOnly = True
   
      mArray2.Clear
      mGridEX2.Rebind
      mFlagKeyOnly = False
   
      GoTo BEFORE_EXIT
   End If

   'Output Data
   'lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   RowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String


   If modeSearch Then


   ' *** Get Data Header ***
   mRateID = SASDGetValue(gSASc, rcode, "RATE_ID")
   mRate_id = mRateID
   mDocNo = SASDGetValue(gSASc, rcode, "DOC_NO")
   mDocNoOld = mDocNo
   mDocDate = SASDGetValue(gSASc, rcode, "DOC_DATE")
   mEffDate = SASDGetValue(gSASc, rcode, "EFF_DATE")
   mExpDate = SASDGetValue(gSASc, rcode, "EXP_DATE")
   mRemark = SASDGetValue(gSASc, rcode, "REMARK")
   txtCreateUser.Text = SASDGetValue(gSASc, rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSASc, rcode, "UPDATE_DATETIME"))
   
   
   ' *** Get Data Detail ***
'   sData = SASDGetValue(gSASc, rcode, "RECORD_COUNT")
'   RowCount = val(sData)

   If RowCount < 1 Then GoTo BEFORE_EXIT

   mArray.Clear
   mArray2.Clear
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, RowPipe, RowCount, CONST_SER_COL_COUNT + 2, rcode) Then GoTo BEFORE_EXIT
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   'ReDim mTmpDataCancelDate(RowCount) As String

   For i = 0 To RowCount - 1
   
      Call cls.SetValue(i, "RECORD")
     
      pRateDID = cls.GetValue(i)
      pRateDohFlag = cls.GetValue(i)
      pEqtypeCode = cls.GetValue(i)
      pRentTypeCode = cls.GetValue(i)
      pRentGroupCode = cls.GetValue(i)
      pEqMakeCode = cls.GetValue(i)
      pEqModelCode = cls.GetValue(i)
      pEqYyyy = cls.GetValue(i)
      pRentGroupName = cls.GetValue(i)
      pEqMakeName = cls.GetValue(i)
      pEqModelName = cls.GetValue(i)
      pRentTypeName = cls.GetValue(i)
      'pOrderNo = cls.GetValue(i)
      pRate01Amt = cls.GetValue(i)
      pRate02Amt = cls.GetValue(i)
      pRate03Amt = cls.GetValue(i)
      pRate04Amt = cls.GetValue(i)
      pRate05Amt = cls.GetValue(i)
      pRate06Amt = cls.GetValue(i)
      pRate07Amt = cls.GetValue(i)
      pRate08Amt = cls.GetValue(i)
      pRate09Amt = cls.GetValue(i)
      pRate10Amt = cls.GetValue(i)
      pRate11Amt = cls.GetValue(i)
      pRate12Amt = cls.GetValue(i)
      pRate13Amt = cls.GetValue(i)
      pRate14Amt = cls.GetValue(i)
      pRate15Amt = cls.GetValue(i)
      pRate16Amt = cls.GetValue(i)
      pRate17Amt = cls.GetValue(i)
      pRate18Amt = cls.GetValue(i)
      pRate19Amt = cls.GetValue(i)
      pRate20Amt = cls.GetValue(i)
      pMonthRateStep = cls.GetValue(i)

      If pEqtypeCode <> pEqTypeCodeOld Or pRentGroupCode <> pRentGroupCodeOld _
         Or pEqMakeCode <> pEqMakeCodeOld Or pEqModelCode <> pEqModelCodeOld _
         Or pEqYyyy <> pEqYyyyOld Or pRateDohFlag <> pRateDohFlagold Then
         pData(CONST_CODE) = pEqtypeCode & "-" & pRentGroupCode
         pData(CONST_NAME) = pEqMakeName
         pData(CONST_EQ_MODEL_NAME) = pEqModelName
         pData(CONST_EQ_YYYY) = pEqYyyy
         pData(CONST_RENT_GROUP_NAME) = pRentGroupName

         pEqTypeCodeOld = pEqtypeCode
         pRentGroupCodeOld = pRentGroupCode
         pEqMakeCodeOld = pEqMakeCode
         pEqModelCodeOld = pEqModelCode
         pEqYyyyOld = pEqYyyy
         pRateDohFlagold = pRateDohFlag
         
      Else
         pData(CONST_RENT_GROUP_NAME) = ""
         pData(CONST_CODE) = ""
         pData(CONST_NAME) = ""
         pData(CONST_EQ_MODEL_NAME) = ""
         pData(CONST_EQ_YYYY) = ""
      End If
      
      
      pData(CONST_RENT_TYPE_NAME) = pRentTypeName
      pData(CONST_MONTH_RATE_STEP) = pMonthRateStep
      
      
      If (pRate01Amt) & (pRate02Amt) & (pRate03Amt) & (pRate04Amt) & (pRate05Amt) _
           & (pRate06Amt) & (pRate07Amt) & (pRate08Amt) & (pRate09Amt) & (pRate10Amt) _
           & (pRate11Amt) & (pRate12Amt) & (pRate13Amt) & (pRate14Amt) & (pRate15Amt) _
           & (pRate16Amt) & (pRate17Amt) & (pRate18Amt) & (pRate19Amt) & (pRate20Amt) = "" Then
           pData(CONST_DETAIL) = "ยังไม่มี"
      Else
            pData(CONST_DETAIL) = ""
      End If
      
      
      pData(CONST_RATE01_AMT) = Format_Rate(pRate01Amt, True)
      pData(CONST_RATE02_AMT) = Format_Rate(pRate02Amt)
      pData(CONST_RATE03_AMT) = Format_Rate(pRate03Amt)
      pData(CONST_RATE04_AMT) = Format_Rate(pRate04Amt)
      pData(CONST_RATE05_AMT) = Format_Rate(pRate05Amt)
      pData(CONST_RATE06_AMT) = Format_Rate(pRate06Amt)
      pData(CONST_RATE07_AMT) = Format_Rate(pRate07Amt)
      pData(CONST_RATE08_AMT) = Format_Rate(pRate08Amt)
      pData(CONST_RATE09_AMT) = Format_Rate(pRate09Amt)
      pData(CONST_RATE10_AMT) = Format_Rate(pRate10Amt)
      pData(CONST_RATE11_AMT) = Format_Rate(pRate11Amt)
      pData(CONST_RATE12_AMT) = Format_Rate(pRate12Amt)
      pData(CONST_RATE13_AMT) = Format_Rate(pRate13Amt)
      pData(CONST_RATE14_AMT) = Format_Rate(pRate14Amt)
      pData(CONST_RATE15_AMT) = Format_Rate(pRate15Amt)
      pData(CONST_RATE16_AMT) = Format_Rate(pRate16Amt)
      pData(CONST_RATE17_AMT) = Format_Rate(pRate17Amt)
      pData(CONST_RATE18_AMT) = Format_Rate(pRate18Amt)
      pData(CONST_RATE19_AMT) = Format_Rate(pRate19Amt)
      pData(CONST_RATE20_AMT) = Format_Rate(pRate20Amt)
      
      pData(CONST_TMP_EQ_MAKE_CODE) = pEqMakeCode
      pData(CONST_TMP_EQ_MAKE_NAME) = pEqMakeName
      pData(CONST_TMP_RENT_GROUP_CODE) = pRentGroupCode
      pData(CONST_TMP_RENT_TYPE_CODE) = pRentTypeCode
      pData(CONST_TMP_RATE_D_ID) = pRateDID
      pData(CONST_TMP_EQ_TYPE_CODE) = pEqtypeCode
      pData(CONST_TMP_EQ_MODEL_CODE) = pEqModelCode
      pData(CONST_TMP_EQ_YYYY) = pEqYyyy


      If pRateDohFlag = CONST_RATE_DOH_FLAG_I Then
         mArray.Add pData
         sCheckStatus = True
      Else
         mArray2.Add pData
         sCheckStatus = True
      End If
      
   Next i
   
   mGridEX.Rebind
   GetRateEquipModelD = True
   modeSearch = False

   mGridEX2.Rebind
   GetRateEquipModelD = True
   modeSearch = False

   ' Fill Data
   txtDocNo.Text = mDocNo
   mskDate(0).Text = ThaiDate(mDocDate)
   mskDate(1).Text = ThaiDate(mEffDate)
   mskDate(2).Text = IIf(mExpDate = "", gConstMskDate, ThaiDate(mExpDate))
   txtRemark.Text = mRemark

   mFlagCheck = True
   
Else

'
End If


   ' Have Data In Grid
   If sCheckStatus Then
      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
'         fraTab(0).enabled = True
'         Frame1(0).enabled = True
'         cmdDetailAdd.enabled = False
'         cmdDetailEdit.enabled = True
      Else
         fraTab(1).Enabled = True
         Frame6.Enabled = True
         cmdDetail2Add.Enabled = False
         cmdDetail2Edit.Enabled = True
      End If
   'Not Have Data In Grid
   Else
      If mRateDohFlag = CONST_RATE_DOH_FLAG_I Then
         fraTab(0).Enabled = True
         Frame1(0).Enabled = True
         cmdDetailAdd.Enabled = True
         cmdDetailEdit.Enabled = False
      Else
         fraTab(1).Enabled = True
         Frame6.Enabled = True
         cmdDetail2Add.Enabled = True
         cmdDetail2Edit.Enabled = False
      End If
   End If


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetRateEquipModelD")
   Err.Raise gErrhandler.LastErrNo, "GetRateEquipModelD", gErrhandler.LastErrMsg
End Function


Private Function UpdateRateEquipModel() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   
   UpdateRateEquipModel = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSASc, "E2_UpdRateEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)

   UpdateRateEquipModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRateEquipModel")
   Err.Raise gErrhandler.LastErrNo, "UpdateRateEquipModel", gErrhandler.LastErrMsg
End Function


Private Function DeleteRateEquipModel() As Boolean
On Error GoTo ErrHandle
   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long

   DeleteRateEquipModel = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RATE_ID", mRateID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSASc, "E2_DelRateEquipModel", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)

   DeleteRateEquipModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteRateEquipModel")
   Err.Raise gErrhandler.LastErrNo, "DeleteRateEquipModel", gErrhandler.LastErrMsg
End Function


Private Function DeleteRateEquipModelD() As Boolean
On Error GoTo ErrHandle

   'InsertServiceTable = False
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim lngCode As Long
   Dim lngRowCount As Long
   
   Dim strDetailType As String
   Dim strServiceDesc As String
   Dim strStatus As String
   
   Dim strEngineerID As String
   Dim strCardID As String
   Dim strFirstName As String
   Dim strLastName As String
   Dim strManHour As String
   Dim strUnitCost As String

   'InsertServiceTable = False
   
   strServiceName = "E2_DelRateEquipModelD"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_NAME", gUser.ORG_NAME) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CENTER", gUser.Org_Center) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "RATE_ID", mRate_id) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_MAKE_CODE", mEqMakeCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RENT_GROUP_CODE", mRentGroupCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "RATE_DOH_FLAG", mRateDohFlag) Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout, lngCode) Then
      GoTo BEFORE_EXIT
   End If
   
   'mServiceTableID = gSASc.SASDGetValue(lngSout, "SERVICE_TABLE_ID")
   
   'InsertServiceTable = True
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   modeDel = True
   

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteRateEquipModelD")
   Err.Raise gErrhandler.LastErrNo, "DeleteRateEquipModel", gErrhandler.LastErrMsg
End Function


' ***** ปุ่ม ค้นหา *****
Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If myCmdSearchDocNo_Click Then
      mRate_id = ""
      mRateID = ""
      mEqMakeCode = ""
      mRentGroupCode = ""
      mEqTypeCode = ""
      mEqModelCode = ""
      Call GetData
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


' ***** Tab Menu *****
Private Sub stbMenuBudgetYear_Click(Index As Integer)
On Error GoTo ErrHandle
    'If Not mLock.LockUI Then
        'Exit Sub
    'End If

   Call SetHide_Head
   
   Select Case Index
      Case 0
         fraTab(0).Visible = True
         mRateDohFlag = CONST_RATE_DOH_FLAG_I
          'frmMain.lblScreenName.Caption = MENU_NAME_0
         frmMain.lblScreenName.Caption = TITLE_NAME
      Case 1
         fraTab(1).Visible = True
         mRateDohFlag = CONST_RATE_DOH_FLAG_O
         'frmMain.lblScreenName.Caption = MENU_NAME_1
         frmMain.lblScreenName.Caption = TITLE_NAME
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMenuBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Call stbMenuBudgetYear.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSM201 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


' ***** ซ่อน Tab Menu *****
Private Sub SetHide_Head()
On Error GoTo ErrHandle
Dim iX As Integer

   '// ไม่แสดง
   For iX = 0 To 1
      fraTab(iX).Visible = False
      fraTab(iX).Width = 10995
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHide_Head")
   Err.Raise gErrhandler.LastErrNo, "SetHide_Head", gErrhandler.LastErrMsg
End Sub

' ***** Set Tab Menu *****
Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMenuBudgetYear
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub


Private Sub setTab()
On Error GoTo ErrHandle

   stbMenuBudgetYear.DrawImage

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   txtDocNo.Enabled = True
   mskDate(0).Enabled = True
   mskDate(1).Enabled = True
   txtRemark.Enabled = True
   
   txtDocNo.Text = ""
   cmdDocNo.Visible = True
   mskDate(0).Text = gConstMskDate
   mskDate(0).Enabled = False
   cmdDate(0).Visible = False
   mskDate(1).Text = gConstMskDate
   mskDate(1).Enabled = False
   cmdDate(1).Visible = False
   txtRemark.Text = ""
   txtRemark.Enabled = False
   
   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   
   '----  Lock Button
   If modeIns Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   End If
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = True
   cmdExportFile.Visible = True
   
   cmdImportFile.Enabled = True
   cmdDetailAdd.Enabled = True
   cmdDetailEdit.Enabled = True
   cmdDetailDel.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Sub

' ***** Mode Button Edit (Head) *****
Private Sub VaildateButtonUpdate()
On Error GoTo ErrHandle

  txtDocNo.Text = mTmpDocNo
  If mTmpDocDate <> "" Then
     mskDate(0).Text = mTmpDocDate
  End If
  If mTmpEffDate <> "" Then
     mskDate(1).Text = mTmpEffDate
  End If
  txtRemark.Text = mTmpRemark

   txtDocNo.Enabled = True
   cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
   mskDate(0).Enabled = False
   cmdDate(0).Visible = False
   mskDate(1).Enabled = False
   cmdDate(1).Visible = False
   txtRemark.Enabled = False
   
   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   
   '----  Lock Button
   cmdAdd.Visible = True
   cmdEdit.Visible = True
   cmdEdit.Enabled = True
   cmdDelete.Visible = True
   cmdSearch.Visible = True
   cmdExportFile.Visible = True
   
   cmdImportFile.Enabled = True
   cmdDetailAdd.Enabled = True
   cmdDetailEdit.Enabled = True
   cmdDelete.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "VaildateButtonUpdate")
   Err.Raise gErrhandler.LastErrNo, "VaildateButtonUpdate", gErrhandler.LastErrMsg
End Sub


Private Sub manageObjectHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Long

   If sMode = Add Or sMode = edit Then
      txtDocNo.Enabled = True
      cmdDocNo.Enabled = False
      mskDate(0).Enabled = True
      cmdDate(0).Enabled = True
      mskDate(1).Enabled = True
      cmdDate(1).Enabled = True
      mskDate(2).Enabled = True
      cmdDate(2).Enabled = True
      txtRemark.Enabled = True
      lblDocDate(1).ForeColor = &HFF0000
      lblEffDate(2).ForeColor = &HFF0000

      
   ElseIf sMode = Ready Then
      txtDocNo.Enabled = True
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDate(0).Enabled = False
      cmdDate(0).Enabled = False
      mskDate(1).Enabled = False
      cmdDate(1).Enabled = False
      mskDate(2).Enabled = False
      cmdDate(2).Enabled = False
      txtRemark.Enabled = False
      lblDocDate(1).ForeColor = &H0&
      lblEffDate(2).ForeColor = &H0&
      
      
   ElseIf sMode = Initial Then
      txtDocNo.Enabled = True
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDate(0).Enabled = False
      cmdDate(0).Enabled = False
      mskDate(1).Enabled = False
      cmdDate(1).Enabled = False
      mskDate(2).Enabled = False
      cmdDate(2).Enabled = False
      txtRemark.Enabled = False
      lblDocDate(1).ForeColor = &HFF0000
      lblEffDate(2).ForeColor = &HFF0000
      

End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectHead")
   Err.Raise gErrhandler.LastErrNo, "manageObjectHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageButtonHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

   If sMode = Add Or sMode = edit Then
      If sMode = Add Then
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
      Else
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
      End If
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = False
      cmdSearch.Enabled = False
      cmdImportFile.Visible = False
      cmdImportFile.Enabled = False
      cmdExportFile.Visible = False
      cmdExportFile.Enabled = False
      cmdSave.Visible = True
      cmdSave.Enabled = True
      cmdCancel.Visible = True
      cmdCancel.Enabled = True
      cmdExit.Visible = False
      cmdExit.Enabled = False
   ElseIf sMode = Ready Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = True And cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = True
      cmdEdit.Enabled = True And cBoolTag(cmdEdit.tag)
      cmdDelete.Visible = True
      cmdDelete.Enabled = True And cBoolTag(cmdDelete.tag)
      cmdSearch.Visible = True
      cmdSearch.Enabled = True And cBoolTag(cmdSearch.tag)
      cmdImportFile.Visible = True
      cmdImportFile.Enabled = True And cBoolTag(cmdImportFile.tag)
      cmdExportFile.Visible = True
      cmdExportFile.Enabled = True And cBoolTag(cmdExportFile.tag)
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True
   
   ElseIf sMode = Initial Then
      cmdAdd.Visible = True
      cmdAdd.Enabled = True And cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = True
      cmdSearch.Enabled = True And cBoolTag(cmdSearch.tag)
      cmdImportFile.Visible = True
      cmdImportFile.Enabled = True And cBoolTag(cmdImportFile.tag)
      cmdExportFile.Visible = True
      cmdExportFile.Enabled = True And cBoolTag(cmdExportFile.tag)
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True

   Else 'Mode Enable = False
      cmdAdd.Visible = False
      cmdAdd.Enabled = False
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = False
      cmdSearch.Enabled = False
      cmdImportFile.Visible = False
      cmdImportFile.Enabled = False
      cmdExportFile.Visible = False
      cmdExportFile.Enabled = False
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = False
      cmdExit.Enabled = False
   
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonHead")
   Err.Raise gErrhandler.LastErrNo, "manageButtonHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageObjectDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Long

   If sMode = Add Or sMode = edit Then
      Frame1(0).Enabled = False
      'cmdImportFile.Visible = False
      'cmdImportFile.enabled = False
      If sMode = Add Then
         cmdDetailAdd.Visible = True
         cmdDetailAdd.Enabled = True
         cmdDetailEdit.Visible = True
         cmdDetailEdit.Enabled = False
      Else
         cmdDetailAdd.Visible = True
         cmdDetailAdd.Enabled = True
         cmdDetailEdit.Visible = True
         cmdDetailEdit.Enabled = True
      End If
      cmdDetailDel.Visible = True
      If GridEX1.ItemCount < 1 Then
         cmdDetailDel.Enabled = False
      Else
         cmdDetailDel.Enabled = True
      End If
      
   ElseIf sMode = Initial Then
      Frame1(0).Enabled = True
      'cmdImportFile.Visible = True
      'cmdImportFile.enabled = False
      cmdDetailAdd.Visible = True
      cmdDetailAdd.Enabled = True
      cmdDetailEdit.Visible = True
      cmdDetailEdit.Enabled = False
      cmdDetailDel.Visible = True
      cmdDetailDel.Enabled = False
      
   ElseIf sMode = Ready Then
      Frame1(0).Enabled = True
      'cmdImportFile.Visible = True
      'cmdImportFile.enabled = True
      cmdDetailAdd.Visible = True
      cmdDetailAdd.Enabled = True
      cmdDetailEdit.Visible = True
      cmdDetailEdit.Enabled = True
      cmdDetailDel.Visible = True
      cmdDetailDel.Enabled = True
      
   Else
      Frame1(0).Enabled = True
      'cmdImportFile.Visible = True
      'cmdImportFile.enabled = False
      cmdDetailAdd.Visible = True
      cmdDetailAdd.Enabled = False
      cmdDetailEdit.Visible = True
      cmdDetailEdit.Enabled = False
      cmdDetailDel.Visible = True
      cmdDetailDel.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectDetail")
   Err.Raise gErrhandler.LastErrNo, "manageObjectDetail", gErrhandler.LastErrMsg
End Sub


Private Sub manageObjectDetail2(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Long

   If sMode = Add Or sMode = edit Then
      Frame1(0).Enabled = False
      'cmdImport2File.Visible = False
      'cmdImport2File.enabled = False
      If sMode = Add Then
         cmdDetail2Add.Visible = True
         cmdDetail2Add.Enabled = True
         cmdDetail2Edit.Visible = True
         cmdDetail2Edit.Enabled = False
      Else
         cmdDetail2Add.Visible = True
         cmdDetail2Add.Enabled = True
         cmdDetail2Edit.Visible = True
         cmdDetail2Edit.Enabled = True
      End If
      cmdDetail2Del.Visible = True
      If GridEX2.ItemCount < 1 Then
         cmdDetail2Del.Enabled = False
      Else
         cmdDetail2Del.Enabled = True
      End If
      
   ElseIf sMode = Initial Then
      Frame1(0).Enabled = True
      'cmdImport2File.Visible = True
      'cmdImport2File.enabled = False
      cmdDetail2Add.Visible = True
      cmdDetail2Add.Enabled = True
      cmdDetail2Edit.Visible = True
      cmdDetail2Edit.Enabled = False
      cmdDetail2Del.Visible = True
      cmdDetail2Del.Enabled = False
      
   ElseIf sMode = Ready Then
      Frame1(0).Enabled = True
      'cmdImport2File.Visible = True
      'cmdImport2File.enabled = True
      cmdDetail2Add.Visible = True
      cmdDetail2Add.Enabled = True
      cmdDetail2Edit.Visible = True
      cmdDetail2Edit.Enabled = True
      cmdDetail2Del.Visible = True
      cmdDetail2Del.Enabled = True
      
   Else
      Frame1(0).Enabled = True
      'cmdImport2File.Visible = True
      'cmdImport2File.enabled = False
      cmdDetail2Add.Visible = True
      cmdDetail2Add.Enabled = False
      cmdDetail2Edit.Visible = True
      cmdDetail2Edit.Enabled = False
      cmdDetail2Del.Visible = True
      cmdDetail2Del.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectDetail2")
   Err.Raise gErrhandler.LastErrNo, "manageObjectDetail2", gErrhandler.LastErrMsg
End Sub









Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If modeSearch Then
      Call ClearField_NonClear_Docno
      mskDate(0) = gConstMskDate
      mskDate(1) = gConstMskDate
      mskDate(2) = gConstMskDate
      txtRemark.Text = ""
      modeSearch = False
      
      screenMode.Mode = Initial
      Call manageObjectHead(screenMode.Mode)
      Call manageButtonHead(screenMode.Mode)
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function GetData()
On Error GoTo ErrHandle
      mFlagCheck = False
      If Trim$(txtDocNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      modeSearch = True
      mEqMakeCode = ""
      mRentGroupCode = ""
      mEqModelCode = ""
      mEqTypeCode = ""
      mEqYyyy = ""
   
      mRateDohFlag = CONST_RATE_DOH_FLAG_I
      If Not GetRateEquipModelD Then
         mFlagCheck = False
         screenMode.Mode = Initial
      Else
         mFlagCheck = True
         screenMode.Mode = Ready
      End If
      
      If fraTab(0).Visible Then
         mRateDohFlag = CONST_RATE_DOH_FLAG_I
      Else
         mRateDohFlag = CONST_RATE_DOH_FLAG_O
      End If
      
      Call manageObjectHead(screenMode.Mode)
      Call manageButtonHead(screenMode.Mode)
      Call manageObjectDetail(Accept)
      Call manageObjectDetail2(Accept)
      
      If Not mFlagCheck Then
         mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
    
      modeSearch = True
BEFORE_EXIT:
   mFlagKeyOnly = False
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function
Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
         
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyDown_Permission(cmdSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
   If screenMode.Mode = Add Or screenMode.Mode = edit Then GoTo BEFORE_EXIT
   
   Call GetData
      


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub








