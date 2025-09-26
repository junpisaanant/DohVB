VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS150 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7350
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11850
   LinkTopic       =   "Form1"
   ScaleHeight     =   7350
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1410
      TabIndex        =   31
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   18
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   20
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   19
         Top             =   180
         Width           =   4095
         _ExtentX        =   7223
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
      Left            =   10320
      TabIndex        =   21
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   17
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2100
      Left            =   0
      TabIndex        =   30
      Top             =   -30
      Width           =   11715
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmEMSS150.frx":0000
         Left            =   8700
         List            =   "frmEMSS150.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1320
         Width           =   1560
      End
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3300
         Style           =   1  'Graphical
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   1320
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgId_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7220
         Style           =   1  'Graphical
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   960
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgId_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2920
         Style           =   1  'Graphical
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   960
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2940
         Style           =   1  'Graphical
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id_to 
         Caption         =   "..."
         Height          =   300
         Left            =   7220
         Style           =   1  'Graphical
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.CommandButton cmdRentGroup_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7220
         Style           =   1  'Graphical
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   600
         Width           =   315
      End
      Begin VB.CommandButton cmdRentGroup_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2920
         Style           =   1  'Graphical
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   600
         Width           =   315
      End
      Begin VB.ComboBox cboEquipStatus 
         Height          =   315
         ItemData        =   "frmEMSS150.frx":0004
         Left            =   6570
         List            =   "frmEMSS150.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1680
         Width           =   3720
      End
      Begin VB.ComboBox cboEquipIndicator 
         Height          =   315
         ItemData        =   "frmEMSS150.frx":0008
         Left            =   2040
         List            =   "frmEMSS150.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1680
         Width           =   3030
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7800
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1320
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5910
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1320
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10350
         TabIndex        =   14
         Top             =   180
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10350
         TabIndex        =   15
         Top             =   540
         Width           =   1215
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4710
         TabIndex        =   7
         Top             =   1320
         Width           =   1185
         _ExtentX        =   2090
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
         Left            =   6570
         TabIndex        =   9
         Top             =   1320
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRentCode_From 
         Height          =   315
         Left            =   2040
         TabIndex        =   2
         Top             =   600
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtRentName_From 
         Height          =   315
         Left            =   3300
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   600
         Width           =   2655
         _ExtentX        =   4683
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
      Begin EMS.SmartTextBox txtRentCode_To 
         Height          =   315
         Left            =   6300
         TabIndex        =   3
         Top             =   600
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtRentName_To 
         Height          =   315
         Left            =   7575
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   600
         Width           =   2685
         _ExtentX        =   4736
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
      Begin EMS.SmartTextBox txtEngId_From 
         Height          =   315
         Left            =   2040
         TabIndex        =   0
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtEngName_from 
         Height          =   315
         Left            =   3300
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   240
         Width           =   2655
         _ExtentX        =   4683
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
      Begin EMS.SmartTextBox txtEngId_To 
         Height          =   315
         Left            =   6300
         TabIndex        =   1
         Top             =   240
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtEngName_to 
         Height          =   315
         Left            =   7575
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   240
         Width           =   2685
         _ExtentX        =   4736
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
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   315
         Left            =   2040
         TabIndex        =   4
         Top             =   960
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3300
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   960
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   99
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
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7575
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   960
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   99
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
      Begin MSMask.MaskEdBox mskOrgid_To 
         Height          =   315
         Left            =   6300
         TabIndex        =   5
         Top             =   960
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskNum_id 
         Height          =   300
         Left            =   2040
         TabIndex        =   6
         Top             =   1320
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8220
         TabIndex        =   48
         Top             =   1350
         Width           =   465
      End
      Begin VB.Label lblEquipNum 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   420
         TabIndex        =   47
         Top             =   1320
         Width           =   1560
      End
      Begin VB.Label Label8 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6030
         TabIndex        =   46
         Top             =   960
         Width           =   195
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   45
         Top             =   990
         Width           =   1860
      End
      Begin VB.Label lblEngId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   780
         TabIndex        =   42
         Top             =   240
         Width           =   1200
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6030
         TabIndex        =   41
         Top             =   240
         Width           =   180
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5880
         TabIndex        =   36
         Top             =   600
         Width           =   315
      End
      Begin VB.Label lblRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1260
         TabIndex        =   38
         Top             =   600
         Width           =   735
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3810
         TabIndex        =   35
         Top             =   1320
         Width           =   885
      End
      Begin VB.Label lblEndDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6345
         TabIndex        =   34
         Top             =   1320
         Width           =   180
      End
      Begin VB.Label lblEquipIndicator 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ดัชนีสภาพเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   33
         Top             =   1680
         Width           =   1635
      End
      Begin VB.Label lblEquipStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5145
         TabIndex        =   32
         Top             =   1680
         Width           =   1380
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7590
      Top             =   6660
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4380
      Left            =   0
      TabIndex        =   16
      Top             =   2100
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   7726
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS150.frx":000C
      FormatStyle(2)  =   "frmEMSS150.frx":0168
      FormatStyle(3)  =   "frmEMSS150.frx":0218
      FormatStyle(4)  =   "frmEMSS150.frx":02CC
      FormatStyle(5)  =   "frmEMSS150.frx":03A4
      FormatStyle(6)  =   "frmEMSS150.frx":045C
      FormatStyle(7)  =   "frmEMSS150.frx":053C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS150.frx":055C
   End
End
Attribute VB_Name = "frmEMSS150"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS150"
Private Const SCREEN_ID = "EMSS150"
Private Const TITLE_NAME = "สืบค้นรายละเอียดเครื่องจักรกล"
Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"

Private mClsReport As clsReport
Private mErrCode As Long
Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_EquipStatus As CgrdArray
Private mCArray_EquipIndicator As CgrdArray
Private DOHID As String

Private Const CONST_COL_COUNT = 18
Private Const CONST_COL_COUNT_EQUIP_STATUS = 2
Private Const CONST_COL_COUNT_EQUIP_INDICATOR = 2

Private Enum COL
   ORDER_NO = 0
   ORG_FULLCODE
   Org_Name
   DOH_NO
   CHASSIS_NUM
   ENGINE_CUR_NAM
   EQ_MAKE_NAME
   EQ_MODEL_NAME
   EQ_IND_DESC
   RECEIPT_DATE
   RENT_GROUP_CODE
   RENT_GROUP_NAME
   EQ_STATUS_NAME
  
  'Hide
   OWNER_ORG_ID
   EQ_MAKE_CODE
   EQ_MODEL_CODE
   EQ_IND_ID
   EQ_STATUS
End Enum

Private Enum COL_EQUIP_STATUS
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
End Enum

Private Enum COL_EQUIP_INDICATOR
   EQ_IND_ID = 0
   EQ_IND_DESC
End Enum

'==================================== SUB PROGRAM ==============================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯ ต้นสังกัด", 5, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 8, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ที่อยู่ปัจจุบัน", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนีสภาพเครื่องจักรกล", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ได้รับเครื่องจักรกล", 8, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 8, jgexAlignCenter)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 8, jgexAlignLeft)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเครื่องจักรกล", 8, jgexAlignLeft)
 
   m_TotalWidth = 40
   
   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   cmdPrint.enabled = False
   cmdToFile.enabled = False
   chkToFile.value = False
   txtToFile.Locked = True
   Frame3.enabled = False
   
   mLock.UnlockUI
   txtEngId_From.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateRentGroup(ByRef txt As control, ByRef txtName As control, ByRef txtEquip As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateRentGroup = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataRent_id(txt.Text, sName, txtEquip.Text) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Sub validateTextBoxRenderGroup(ByVal sFlagRender As Boolean)
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   
   If sFlagRender Then
      If Trim$(txtEngId_From.Text) <> "" And Trim$(txtEngId_To.Text) <> "" Then
         txtRentCode_From.Text = ""
         txtRentName_From.Text = ""
         txtRentCode_To.Text = ""
         txtRentName_To.Text = ""
         txtRentCode_From.enabled = False
         cmdRentGroup_From.enabled = False
         txtRentCode_To.enabled = False
         cmdRentGroup_To.enabled = False
      Else
         txtRentCode_From.enabled = True
         cmdRentGroup_From.enabled = True
         txtRentCode_To.enabled = True
         cmdRentGroup_To.enabled = True
      End If
      If Trim$(txtEngId_From.Text) = "" Then
         txtRentCode_From.enabled = False
         cmdRentGroup_From.enabled = False
         txtRentCode_To.enabled = False
         cmdRentGroup_To.enabled = False
      End If
   Else
      txtRentCode_From.enabled = True
      cmdRentGroup_From.enabled = True
      txtRentCode_To.enabled = True
      cmdRentGroup_To.enabled = True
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


Private Function Validate_MskDoh_id(ByVal MskEd As MaskEdBox) As Boolean
On Error GoTo ErrHandle

 Dim sFormat As String
 Dim intLenght As Integer
 
   Validate_MskDoh_id = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
      intLenght = 9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
      intLenght = 8
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
     Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
     GoTo BEFORE_EXIT
   Else
     Validate_MskDoh_id = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskDoh_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim ENG_ID_FROM As String
   Dim ENG_ID_TO As String
   Dim ORG_ID_FROM As String
   Dim ORG_ID_TO As String
   Dim RENT_ID_FROM As String
   Dim RENT_ID_TO As String
   Dim DohNo As String
   Dim isFromSetFocus As Boolean
         
   ENG_ID_FROM = Trim$(txtEngId_From.Text)
   ENG_ID_TO = Trim$(txtEngId_To.Text)
   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)
   RENT_ID_FROM = Trim$(txtRentCode_From.Text)
   RENT_ID_TO = Trim$(txtRentCode_To.Text)
   DohNo = Trim$(Replace(Trim$(Replace(mskNum_id.Text, "-", "")), "_", ""))
      
   If ENG_ID_FROM = "" And ENG_ID_TO = "" _
      And RENT_ID_FROM = "" And RENT_ID_TO = "" _
      And ORG_ID_FROM = gConstOrgFormat And ORG_ID_TO = gConstOrgFormat _
      And (mskNum_id.Text = gConstMachineFormat9 Or mskNum_id.Text = gConstMachineFormat8) _
      And mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate _
      And cboEquipIndicator.listindex = -1 And cboEquipStatus.listindex = -1 Then
      
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEngId_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '******************ENG_ID***************'
   If ENG_ID_FROM <> "" Then
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, lblEngId.Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
      If ENG_ID_TO = "" Then
         txtEngId_To.Text = txtEngId_From.Text
         If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      End If
   End If
   If ENG_ID_TO <> "" Then
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      If ENG_ID_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(ENG_ID_FROM) > val(ENG_ID_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************RENT_GROUP***************'
   ENG_ID_TO = Trim$(txtEngId_To.Text)
   If RENT_ID_FROM <> "" Then
      If Not ValidateRentGroup(txtRentCode_From, txtRentName_From, txtEngId_From, "กลุ่มเครื่องจักรกลเริ่มต้น") Then: GoTo BEFORE_EXIT
      If ENG_ID_FROM = ENG_ID_TO And txtRentCode_To.Text = "" Then
         txtRentCode_To.Text = txtRentCode_From.Text
         If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then: GoTo BEFORE_EXIT
      End If
   End If
   If RENT_ID_TO <> "" Then
      If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then: GoTo BEFORE_EXIT
      If RENT_ID_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRentCode_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(RENT_ID_FROM) > val(RENT_ID_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRentCode_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************ORG_ID***************'
   If Not Global_Validate_OrgCode_FromTo(mskOrgid_from, mskOrgid_To, txtOrgName_From, txtOrgName_To, False, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrgid_from.enabled Then mskOrgid_from.SetFocus
      Else
         If mskOrgid_To.enabled Then mskOrgid_To.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskNum_id.Text) <> gConstMachineFormat9 And Trim$(mskNum_id.Text) <> gConstMachineFormat8 Then
      If Not Validate_MskDoh_id(mskNum_id) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskNum_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , lblDate.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , lblDate.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่ตรวจรับ", "ถึง", False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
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

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sChek As String
   Dim sID As String
   Dim sType As String

   LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblEngId.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRent_id(ByRef sRentID As String, sRentName As String, sEquip_ID) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sEng_id As String
   Dim sRent_group As String
   Dim sStatus As String
   Dim sOk As String
   Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRent_id = False

   sEng_id = Trim$(sEquip_ID)
   sRent_group = Trim$(sRentID)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   sRentName = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   
   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function

Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle

   Dim frm As frmEMSS138
   Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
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

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEquipIndicator() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(CONST_COL_COUNT_EQUIP_STATUS) As String
   Dim i As Long
   
   LoadDataEquipIndicator = False
   
   Call mCArray_EquipIndicator.init(CONST_COL_COUNT_EQUIP_INDICATOR)
   mCArray_EquipIndicator.Clear
   
   cboEquipIndicator.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E8_LstEquipIndicator", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   For i = 0 To RowCount - 1
      pData(COL_EQUIP_INDICATOR.EQ_IND_ID) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_ID", i)
      pData(COL_EQUIP_INDICATOR.EQ_IND_DESC) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_DESC", i)
      
      mCArray_EquipIndicator.Add pData
      Call cboEquipIndicator.AddItem(pData(COL_EQUIP_INDICATOR.EQ_IND_DESC), i)
   Next

   LoadDataEquipIndicator = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEquipIndicator")
   Err.Raise gErrhandler.LastErrNo, "LoadEquip_Indicator", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEquipStatus() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_EQUIP_STATUS) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadDataEquipStatus = False

   Call mCArray_EquipStatus.init(CONST_COL_COUNT_EQUIP_STATUS)
   mCArray_EquipStatus.Clear
   
   cboEquipStatus.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstEquipStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   
   For i = 0 To RowCount - 1
      pData(COL_EQUIP_STATUS.EQUIP_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL_EQUIP_STATUS.EQUIP_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray_EquipStatus.Add pData
      Call cboEquipStatus.AddItem(pData(COL_EQUIP_STATUS.EQUIP_STATUS_NAME), i)
   Next i

   LoadDataEquipStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEquipStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   Dim sStatus As String
   Dim EQ_Type_From As String
   Dim EQ_Type_To As String
   Dim RentGroup_From As String
   Dim RentGroup_To As String
   Dim ORG_From As String
   Dim ORG_To As String
   Dim StartDate As String
   Dim EndDate As String
   Dim EquipIndicator As String
   Dim EquipStatus As String
   Dim DohNo As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_OWNER_ORG_ID As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_DOH_NO As String
   Dim out_CHASSIS_NUM As String
   Dim out_ENGINE_CUR_NAM As String
   Dim out_EQ_MAKE_CODE As String
   Dim out_EQ_MAKE_NAME As String
   Dim out_EQ_MODEL_CODE As String
   Dim out_EQ_MODEL_NAME As String
   Dim out_EQ_IND_ID As String
   Dim out_EQ_IND_DESC As String
   Dim out_RECEIPT_DATE As String
   Dim out_RENT_GROUP_CODE As String
   Dim out_RENT_GROUP_NAME As String
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_OWNER_ORG_ID As Long
   Dim lng_ORG_FULLCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_DOH_NO As Long
   Dim lng_CHASSIS_NUM As Long
   Dim lng_ENGINE_CUR_NAM As Long
   Dim lng_EQ_MAKE_CODE As Long
   Dim lng_EQ_MAKE_NAME As Long
   Dim lng_EQ_MODEL_CODE As Long
   Dim lng_EQ_MODEL_NAME As Long
   Dim lng_EQ_IND_ID As Long
   Dim lng_EQ_IND_DESC As Long
   Dim lng_RECEIPT_DATE As Long
   Dim lng_RENT_GROUP_CODE As Long
   Dim lng_RENT_GROUP_NAME As Long
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   DohNo = Trim$(Replace(Trim$(Replace(mskNum_id.Text, "-", "")), "_", ""))

   EQ_Type_From = Trim$(txtEngId_From.Text)
   EQ_Type_To = Trim$(txtEngId_To.Text)
   
   RentGroup_From = Trim$(txtRentCode_From.Text)
   RentGroup_To = Trim$(txtRentCode_To.Text)
   
      
   If cboStatus.Text <> "" Then
      Select Case cboStatus.Text
         Case "ทั้งหมด"
            sStatus = ""
         Case "ที่มีอยู่"
            sStatus = "Y"
         Case "จำหน่ายแล้ว"
            sStatus = "D"
      End Select
   Else
      sStatus = ""
   End If
   
   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
      ORG_From = Format_Org(Trim$(mskOrgid_from.Text), False)
   End If
   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
      ORG_To = Format_Org(Trim$(mskOrgid_To.Text), False)
   End If
   
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
      StartDate = DateDMY2YMD(mskDate(0).Text)
   End If
   
   If Trim$(mskDate(1).Text) <> gConstMskDate Then
      EndDate = DateDMY2YMD(mskDate(1).Text)
   End If
   
   If cboEquipIndicator.listindex <> -1 Then
      EquipIndicator = mCArray_EquipIndicator(cboEquipIndicator.listindex + 1, COL_EQUIP_INDICATOR.EQ_IND_ID)
   End If
   
   If cboEquipStatus.listindex <> -1 Then
      EquipStatus = mCArray_EquipStatus(cboEquipStatus.listindex + 1, COL_EQUIP_STATUS.EQUIP_STATUS)
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", EQ_Type_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", EQ_Type_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_RENT_GROUP_CODE", RentGroup_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_RENT_GROUP_CODE", RentGroup_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", ORG_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", ORG_To) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", DOHID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", DohNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REC_DATE", StartDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REC_DATE", EndDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ID", EquipIndicator) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_STATUS", EquipStatus) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_SrhEquipDetail", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_OWNER_ORG_ID = SASDGetValue(gSaSc, rcode, "OWNER_ORG_ID")
   out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   out_ENGINE_CUR_NAM = SASDGetValue(gSaSc, rcode, "ENGINE_CUR_NUM")
   out_EQ_MAKE_CODE = SASDGetValue(gSaSc, rcode, "EQ_MAKE_CODE")
   out_EQ_MAKE_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_NAME")
   out_EQ_MODEL_CODE = SASDGetValue(gSaSc, rcode, "EQ_MODEL_CODE")
   out_EQ_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MODEL_NAME")
   out_EQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
   out_EQ_IND_DESC = SASDGetValue(gSaSc, rcode, "EQ_IND_DESC")
   out_RECEIPT_DATE = SASDGetValue(gSaSc, rcode, "RECEIPT_DATE")
   out_RENT_GROUP_CODE = SASDGetValue(gSaSc, rcode, "RENT_GROUP_CODE")
   out_RENT_GROUP_NAME = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   lng_OWNER_ORG_ID = 1
   lng_ORG_FULLCODE = 1
   lng_ORG_NAME = 1
   lng_DOH_NO = 1
   lng_CHASSIS_NUM = 1
   lng_ENGINE_CUR_NAM = 1
   lng_EQ_MAKE_CODE = 1
   lng_EQ_MAKE_NAME = 1
   lng_EQ_MODEL_CODE = 1
   lng_EQ_MODEL_NAME = 1
   lng_EQ_IND_ID = 1
   lng_EQ_IND_DESC = 1
   lng_RECEIPT_DATE = 1
   lng_RENT_GROUP_CODE = 1
   lng_RENT_GROUP_NAME = 1
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1

   For i = 0 To RowCount - 1
      pData(COL.ORDER_NO) = i + 1
      pData(COL.OWNER_ORG_ID) = Trim$(GetParam(out_OWNER_ORG_ID, lng_OWNER_ORG_ID, blnEOF))
      pData(COL.ORG_FULLCODE) = Format_Org(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)))
      pData(COL.Org_Name) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(COL.DOH_NO) = Format_Machine(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
      pData(COL.CHASSIS_NUM) = Trim$(GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF))
      pData(COL.ENGINE_CUR_NAM) = Trim$(GetParam(out_ENGINE_CUR_NAM, lng_ENGINE_CUR_NAM, blnEOF))
      pData(COL.EQ_MAKE_CODE) = Trim$(GetParam(out_EQ_MAKE_CODE, lng_EQ_MAKE_CODE, blnEOF))
      pData(COL.EQ_MAKE_NAME) = Trim$(GetParam(out_EQ_MAKE_NAME, lng_EQ_MAKE_NAME, blnEOF))
      pData(COL.EQ_MODEL_CODE) = Trim$(GetParam(out_EQ_MODEL_CODE, lng_EQ_MODEL_CODE, blnEOF))
      pData(COL.EQ_MODEL_NAME) = Trim$(GetParam(out_EQ_MODEL_NAME, lng_EQ_MODEL_NAME, blnEOF))
      pData(COL.EQ_IND_ID) = Trim$(GetParam(out_EQ_IND_ID, lng_EQ_IND_ID, blnEOF))
      pData(COL.EQ_IND_DESC) = Trim$(GetParam(out_EQ_IND_DESC, lng_EQ_IND_DESC, blnEOF))
      pData(COL.RECEIPT_DATE) = modDate.ThaiDate(Trim$(GetParam(out_RECEIPT_DATE, lng_RECEIPT_DATE, blnEOF)))
      pData(COL.RENT_GROUP_CODE) = Trim$(GetParam(out_RENT_GROUP_CODE, lng_RENT_GROUP_CODE, blnEOF))
      pData(COL.RENT_GROUP_NAME) = Trim$(GetParam(out_RENT_GROUP_NAME, lng_RENT_GROUP_NAME, blnEOF))
      pData(COL.EQ_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQ_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))

      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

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
      chkToFile.value = Unchecked
      cmdToFile.enabled = False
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

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArray_EquipStatus = New CgrdArray
   Set mCArray_EquipIndicator = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadDataEquipStatus
   Call LoadDataEquipIndicator

   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ที่มีอยู่"
   cboStatus.AddItem "จำหน่ายแล้ว"
   cboStatus.listindex = 0
   
   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   mskNum_id.Mask = GetDohMask()
   
   txtRentCode_From.enabled = False
   cmdRentGroup_From.enabled = False
   txtRentCode_To.enabled = False
   cmdRentGroup_To.enabled = False
   
   mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName_From.Text = gUser.Org_Name
'   txtYear.Text = gUser.Default_Budget_Year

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set mCArray_EquipStatus = Nothing
   Set mCArray_EquipIndicator = Nothing
   Set frmEMSS150 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If
   
   If Not LoadData Then
      mCArray.Clear
      mCGridEx.Rebind
      cmdPrint.enabled = True 'just for print
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = False
   Else
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = True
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

'======================================= LOOKUP ================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   txtRentName_From.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNum_id_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNum_id_GotFocus()
On Error GoTo ErrHandle

   If mskNum_id.Text <> gConstMachineFormat9 Or mskNum_id.Text <> gConstMachineFormat8 Then Call SetHighLightMaskEdBox(mskNum_id)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_Id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   
   Dim frm As frmEMSS128
   Set frm = New frmEMSS128
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mskNum_id.Text = frm.DOH_NO
      DOHID = frm.DOH_ID
   End If
   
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

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_from_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_from = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_from, , "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_from, txtOrgName_From)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_Change()
On Error GoTo ErrHandle

   txtOrgName_To.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_To, , "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_Change()
On Error GoTo ErrHandle

   txtEngName_from.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   If Trim$(txtEngId_From.Text) <> "" Then
      Call validateTextBoxRenderGroup(False)
   Else
      txtRentCode_From.Text = ""
      txtRentCode_To.Text = ""
      Call validateTextBoxRenderGroup(True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_From.Text = frm.gId
         txtEngName_from.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_Change()
On Error GoTo ErrHandle

   txtEngName_to.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   If Trim$(txtEngId_To.Text) <> "" Then
      If Trim$(txtEngId_From.Text) = Trim$(txtEngId_To.Text) Then
         Call validateTextBoxRenderGroup(False)
      Else
         Call validateTextBoxRenderGroup(True)
      End If
   Else
      Call validateTextBoxRenderGroup(True)
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_to_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_To.Text = frm.gId
         txtEngName_to.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_From_Change()
On Error GoTo ErrHandle

   txtRentName_From.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRentCode_From)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtRentCode_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then
         txtRentCode_From.Text = ""
         txtRentName_From.Text = ""
         GoTo BEFORE_EXIT
      End If
      If Not ValidateRentGroup(txtRentCode_From, txtRentName_From, txtEngId_From, "กลุ่มเครื่องจักรกลเริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sData As String
   Dim frm As frmEMSS228
   Set frm = New frmEMSS228
   
   If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then
      txtRentCode_From.Text = ""
      txtRentName_From.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   frm.EQ_TYPE_CODE = Trim$(txtEngId_From.Text)
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentCode_From.Text = frm.RENT_GROUP_CODE
         txtRentName_From.Text = frm.RENT_GROUP_NAME
         If Not ValidateRentGroup(txtRentCode_From, txtRentName_From, txtEngId_From, "กลุ่มเครื่องจักรกลเริ่มต้น") Then: GoTo BEFORE_EXIT
      End If
   End If
   
   mLock.UnlockUI: If txtRentCode_From.enabled Then txtRentCode_From.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_To_Change()
On Error GoTo ErrHandle

   txtRentName_To.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRentCode_To)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtRentCode_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then
         txtRentCode_To.Text = ""
         txtRentName_To.Text = ""
         GoTo BEFORE_EXIT
      End If
      If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sData As String
   Dim frm As frmEMSS228
   Set frm = New frmEMSS228
   
   If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then
      txtRentCode_To.Text = ""
      txtRentName_To.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   frm.EQ_TYPE_CODE = Trim$(txtEngId_To.Text)
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentCode_To.Text = frm.RENT_GROUP_CODE
         txtRentName_To.Text = frm.RENT_GROUP_NAME
         If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then: GoTo BEFORE_EXIT
      End If
   End If
   
   mLock.UnlockUI: If txtRentCode_To.enabled Then txtRentCode_To.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= FILE ================================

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

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long

'#############  Load Form Preview ################
   Load frmPreview
      
   Set mClsReport = New clsRptEMSS150

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mCArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
