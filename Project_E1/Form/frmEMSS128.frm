VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS128 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลหมายเลขรหัสกรม"
   ClientHeight    =   7440
   ClientLeft      =   2055
   ClientTop       =   2925
   ClientWidth     =   10830
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7440
   ScaleWidth      =   10830
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2400
      Left            =   60
      TabIndex        =   22
      Top             =   60
      Width           =   10710
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   8895
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1620
         Width           =   1230
      End
      Begin VB.ComboBox cboEQ_Status 
         Height          =   315
         Left            =   6720
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1980
         Width           =   3400
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2250
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   540
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6375
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   540
         Width           =   315
      End
      Begin VB.CommandButton cmdRentGroup 
         Caption         =   "..."
         Height          =   300
         Left            =   2250
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1245
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Cap 
         Caption         =   "..."
         Height          =   300
         Left            =   2250
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1950
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Make 
         Caption         =   "..."
         Height          =   300
         Left            =   2250
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1590
         Width           =   315
      End
      Begin VB.CommandButton cmdId_Eng 
         Caption         =   "..."
         Height          =   300
         Left            =   2250
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   900
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9120
         TabIndex        =   17
         Top             =   510
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9120
         TabIndex        =   18
         Top             =   840
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDoh_id 
         Height          =   315
         Left            =   1590
         TabIndex        =   4
         Top             =   900
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtMake_id 
         Height          =   315
         Left            =   1590
         TabIndex        =   8
         Top             =   1590
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtEff_id 
         Height          =   315
         Left            =   1590
         TabIndex        =   10
         Top             =   1950
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   1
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
      Begin EMS.SmartTextBox txtRunning 
         Height          =   315
         Left            =   6735
         TabIndex        =   12
         Top             =   900
         Width           =   990
         _ExtentX        =   1746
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   6735
         TabIndex        =   13
         Top             =   1260
         Width           =   990
         _ExtentX        =   1746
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
      Begin EMS.SmartTextBox txtRegNo 
         Height          =   315
         Left            =   6735
         TabIndex        =   14
         Top             =   1620
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin EMS.SmartTextBox txtDoh_name 
         Height          =   315
         Left            =   2610
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   900
         Width           =   2325
         _ExtentX        =   4101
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
      Begin EMS.SmartTextBox txtMake_name 
         Height          =   315
         Left            =   2610
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   1590
         Width           =   2325
         _ExtentX        =   4101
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
      Begin EMS.SmartTextBox txtEff_name 
         Height          =   315
         Left            =   2610
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1950
         Width           =   2325
         _ExtentX        =   4101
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
      Begin EMS.SmartTextBox txtRentGroupCode 
         Height          =   315
         Left            =   1590
         TabIndex        =   6
         Top             =   1245
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtRentGroupName 
         Height          =   315
         Left            =   2610
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1245
         Width           =   2325
         _ExtentX        =   4101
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   0
         Left            =   2610
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   540
         Width           =   2325
         _ExtentX        =   4101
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   6735
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   540
         Width           =   2325
         _ExtentX        =   4101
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   0
         Left            =   1590
         TabIndex        =   0
         Top             =   540
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Index           =   1
         Left            =   5715
         TabIndex        =   2
         Top             =   540
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   8280
         TabIndex        =   40
         Top             =   1620
         Width           =   555
      End
      Begin VB.Label lblEQ_Status 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5100
         TabIndex        =   39
         Top             =   1980
         Width           =   1545
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์ฯต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   495
         TabIndex        =   38
         Top             =   540
         Width           =   1035
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5295
         TabIndex        =   37
         Top             =   540
         Width           =   315
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   6
         Left            =   300
         TabIndex        =   34
         Top             =   1230
         Width           =   1215
      End
      Begin VB.Label lblCond 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เครื่องจักรงานเงินทุน ฯ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1620
         TabIndex        =   32
         Top             =   180
         Width           =   6210
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปี ค.ศ."
         Height          =   195
         Index           =   3
         Left            =   6180
         TabIndex        =   28
         Top             =   1260
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Running Number"
         Height          =   195
         Index           =   1
         Left            =   5445
         TabIndex        =   27
         Top             =   900
         Width           =   1200
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขทะเบียน"
         Height          =   195
         Index           =   5
         Left            =   5400
         TabIndex        =   26
         Top             =   1620
         Width           =   1245
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   315
         TabIndex        =   25
         Top             =   885
         Width           =   1200
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         Height          =   195
         Index           =   2
         Left            =   930
         TabIndex        =   24
         Top             =   1590
         Width           =   585
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสสมรรถนะ"
         Height          =   195
         Index           =   4
         Left            =   555
         TabIndex        =   23
         Top             =   1950
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   20
      Top             =   6990
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9255
      TabIndex        =   21
      Top             =   6990
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4440
      Left            =   60
      TabIndex        =   19
      Top             =   2490
      Width           =   10710
      _ExtentX        =   18891
      _ExtentY        =   7832
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   9
      Column(1)       =   "frmEMSS128.frx":0000
      Column(2)       =   "frmEMSS128.frx":0180
      Column(3)       =   "frmEMSS128.frx":02A8
      Column(4)       =   "frmEMSS128.frx":03F8
      Column(5)       =   "frmEMSS128.frx":0510
      Column(6)       =   "frmEMSS128.frx":0628
      Column(7)       =   "frmEMSS128.frx":0750
      Column(8)       =   "frmEMSS128.frx":0848
      Column(9)       =   "frmEMSS128.frx":0958
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS128.frx":0A54
      FormatStyle(2)  =   "frmEMSS128.frx":0BB0
      FormatStyle(3)  =   "frmEMSS128.frx":0C60
      FormatStyle(4)  =   "frmEMSS128.frx":0D14
      FormatStyle(5)  =   "frmEMSS128.frx":0DEC
      FormatStyle(6)  =   "frmEMSS128.frx":0EA4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS128.frx":0F84
   End
End
Attribute VB_Name = "frmEMSS128"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS128"
Private Const SCREEN_ID = "EMSS128"
Private Const TITLE_NAME = "ข้อมูลหมายเลขรหัสกรม"

Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long

Private mbActived As Boolean

Private Const CONST_CHECKBOX = 1

Private Const CONST_DOH_ID = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQ_DOH_NO = 2
Private Const CONST_EQ_TYPE_NAME = 3
Private Const CONST_EQ_CAP_NAME = 4
Private Const CONST_EQ_MAKE_NAME = 5
Private Const CONST_LICENSE_NUM = 6
Private Const CONST_CHASSIS_NUM = 7
Private Const CONST_ENGINE_CUR_NUM = 8
Private Const CONST_ORG_NAME = 9
Private Const CONST_EQ_STATUS = 10
Private Const CONST_ORG_CODE = 11
Private Const CONST_DISPOSAL_DATE = 12
Private Const CONST_RENT_GROUP_NAME = 13
Private Const CONST_COL_COUNT = 14

Private Const Check_True As String = -1
Private Const Check_False As String = 0


Private Const COLL_DOH_ID = 0
Private Const COLL_DOH_NO = 1
Private Const COLL_RENT_GROUP_NAME = 2
Private Const COLL_COUNT = 3


Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mArrayDohID As CgrdArray
Private mArrayChecked As CgrdArray

Private m_colClsSup As Collection

Private iModeOld As Enum_ScrMode

Private BUDGET_EQUIP_TYPE As String
Private m_FRMCancel As Boolean
Private mFlagCheckboxInGrid As Boolean
Private mData() As String

Private msDoh_id As String
Private m_Doh_no As String
Private License As String
Private m_Cancel As Boolean
Private m_EQ_DOH_NO As String
Private m_DISPOSAL_DATE As String
Private mSERVICE_OPTION As String
Private Const mConstMachineFormat13 = "__-_____-____-__"
Private Const mConstMachineFormat14 = "__-_____-____-__-_"
Private Const mConstMachineMask13 = "##-#####-####-##"
Private Const mConstMachineMask14 = "##-#####-####-##-#"

Private mCArray_EquipStatus As CgrdArray
Private Enum COL
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
   count
End Enum


Public Property Get LoadFormCancel() As Boolean
On Error GoTo ErrHandle

        LoadFormCancel = m_FRMCancel
                
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_LoadFormCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_LoadFormCancel", gErrhandler.LastErrMsg
        
End Property

Public Property Get DISPOSAL_DATE() As String
   DISPOSAL_DATE = m_DISPOSAL_DATE
End Property

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle

        SelectCancel = m_Cancel
        
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get DOH_NO() As String
On Error GoTo ErrHandle

      DOH_NO = m_Doh_no
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_NO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_NO", gErrhandler.LastErrMsg
End Property

Public Property Get DOH_ID() As String
On Error GoTo ErrHandle

      DOH_ID = msDoh_id
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_ID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_ID", gErrhandler.LastErrMsg
End Property

Public Property Get License_Num() As String
On Error GoTo ErrHandle

      License_Num = License
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_ID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_ID", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_DOH_NO() As String
On Error GoTo ErrHandle

      EQ_DOH_NO = m_EQ_DOH_NO
      
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_DOH_NO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_DOH_NO", gErrhandler.LastErrMsg
End Property


Public Property Let gFlagCheckboxInGrid(pFlagData As Boolean)
'   If Not pFlagData Is Nothing Then
      If pFlagData Then
         mFlagCheckboxInGrid = pFlagData
      Else
         mFlagCheckboxInGrid = False
      End If
'   Else
'      mFlagCheckboxInGrid = False
'   End If
End Property

Public Property Get gARRAY_DOH_ID() As CgrdArray
     Set gARRAY_DOH_ID = mArrayDohID
End Property

Public Property Set gARRAY_DATA_IN_GRID(data As CgrdArray)
     Set mArrayChecked = New CgrdArray
     Call mArrayChecked.init(3)
     mArrayChecked.Clear
     Set mArrayChecked = data
End Property


Public Property Let lSERVICE_OPTION(pData As String)
On Error GoTo ErrHandle
   mSERVICE_OPTION = pData
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_lSERVICE_OPTION")
   Err.Raise gErrhandler.LastErrNo, "PropLet_lSERVICE_OPTION", gErrhandler.LastErrMsg
End Property

Private Sub cboEQ_Status_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEQ_Status_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   cmdChoose.enabled = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub cboEQ_Status_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEQ_Status_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEQ_Status_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   cmdChoose.enabled = False
   
   If mSERVICE_OPTION <> "" Then
      mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
      mskOrgCode(1).Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName(0).Text = gUser.org_name
      txtOrgName(1).Text = gUser.org_name
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If


   Call LoadDataOrgList(mskOrgCode(Index), txtOrgName(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle
   
   Call OnCmdRentGroupClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_Click")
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
   
   If Not ValidateData Then
      Call ClearGrid
      GoTo BEFORE_EXIT
   End If
   If Not MySearchClick Then
      Call ClearGrid
      txtDoh_id.SetFocus
   Else
      cmdChoose.enabled = True
      mLock.UnlockUI
      grdData.SetFocus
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

Private Sub LoadDataOrgList(ByRef txt As control, ByRef txtName As control)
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
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrgList")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrgList", gErrhandler.LastErrMsg
End Sub


Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Colcount As Long
Dim RowCount As Long
Dim sData As String
Dim sDOH_ID As String
Dim sMake_id As String
Dim sEff_id As String
Dim sRun As String
Dim sYear As String
Dim sReg As String, sReg_like As String
Dim sEQ_STATUS As String
Dim sStatus As String
Dim pData() As String
Dim i As Long
Dim lRows As Long
Dim lCols As Long
Dim blnFlagOverLimitRows As Boolean
Dim blnEOF As Boolean
   
   MySearchClick = False

   sDOH_ID = Trim$(txtDoh_id.Text)
   sMake_id = Trim$(txtMake_id.Text)
   sEff_id = Trim$(txtEff_id.Text)
   sRun = Trim$(txtRunning.Text)
   sYear = Trim$(txtYear.Text)
   sReg = ReplaceStarWithPercent(Trim$(txtRegNo.Text), sReg_like)
   sEQ_STATUS = mCArray_EquipStatus(cboEQ_Status.listindex + 1, COL.EQUIP_STATUS)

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

   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbCritical, "Error")
      GoTo BEFORE_EXIT
   End If
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If mSERVICE_OPTION <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mSERVICE_OPTION) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Replace(Replace(mskOrgCode(0).Text, "_", ""), "-", "")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Replace(Replace(mskOrgCode(1).Text, "_", ""), "-", "")) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sDOH_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sMake_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sEff_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_NUM", sRun) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM", sReg) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LICENSE_NUM_LIKE", sReg_like) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", txtRentGroupCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Trim$(sEQ_STATUS) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_STATUS", sEQ_STATUS) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sStatus) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_STATUS", sStatus) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_LstEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)

   If mFlagCheckboxInGrid Then
      ReDim pData(CONST_COL_COUNT) As String
   Else
      ReDim pData(CONST_COL_COUNT - 1) As String
   End If

   For lRows = 0 To RowCount - 1
      lCols = 1
      sData = gSaSc.SASDGetValue(rcode, "RECORD" & "[" & lRows & "]")
      If mFlagCheckboxInGrid Then
         pData(CONST_DOH_ID) = GetParam(sData, lCols, blnEOF)
         pData(CONST_DOH_NO + 1) = Format_Machine(GetParam(sData, lCols, blnEOF))
         pData(CONST_EQ_DOH_NO + 1) = Format_DohId(GetParam(sData, lCols, blnEOF))
         pData(CONST_EQ_TYPE_NAME + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_EQ_CAP_NAME + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_LICENSE_NUM + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_CHASSIS_NUM + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_ENGINE_CUR_NUM + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_ORG_NAME + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_EQ_MAKE_NAME + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_ORG_CODE + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_EQ_STATUS + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_DISPOSAL_DATE + 1) = GetParam(sData, lCols, blnEOF)
         pData(CONST_RENT_GROUP_NAME + 1) = GetParam(sData, lCols, blnEOF)
      Else
         pData(CONST_DOH_ID) = GetParam(sData, lCols, blnEOF)
         pData(CONST_DOH_NO) = Format_Machine(GetParam(sData, lCols, blnEOF))
         pData(CONST_EQ_DOH_NO) = Format_DohId(GetParam(sData, lCols, blnEOF))
         pData(CONST_EQ_TYPE_NAME) = GetParam(sData, lCols, blnEOF)
         pData(CONST_EQ_CAP_NAME) = GetParam(sData, lCols, blnEOF)
         pData(CONST_LICENSE_NUM) = GetParam(sData, lCols, blnEOF)
         pData(CONST_CHASSIS_NUM) = GetParam(sData, lCols, blnEOF)
         pData(CONST_ENGINE_CUR_NUM) = GetParam(sData, lCols, blnEOF)
         pData(CONST_ORG_NAME) = GetParam(sData, lCols, blnEOF)
         pData(CONST_EQ_MAKE_NAME) = GetParam(sData, lCols, blnEOF)
         pData(CONST_ORG_CODE) = GetParam(sData, lCols, blnEOF)
         pData(CONST_EQ_STATUS) = GetParam(sData, lCols, blnEOF)
         pData(CONST_DISPOSAL_DATE) = GetParam(sData, lCols, blnEOF)
         pData(CONST_RENT_GROUP_NAME) = GetParam(sData, lCols, blnEOF)
      End If


      'pData(CONST_DOH_NO) = Format_Machine(GetParam(sData, lCols, blnEOF))
      mCArray.Add pData
   Next lRows


   
   MySearchClick = True

   If Not gSaSc.SASDFree(pSASD) Then
      MsgBox "SASD Free Error : " & gSaSc.GetLastError
   End If
BEFORE_EXIT:
   mCGridEx.Rebind
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
   If mbActived = False Then
      If txtDoh_id.enabled And txtDoh_id.Visible Then
         txtDoh_id.SetFocus
      End If
      mbActived = True
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Set mCArray_EquipStatus = New CgrdArray
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call initGrid
   cmdChoose.enabled = False
   BUDGET_EQUIP_TYPE = gCurrBudgetType
   Select Case gCurrBudgetType
   Case gBudgetEquipType.Gov_Code
      lblCond.Caption = "เครื่องจักรกล" & gBudgetEquipType.Gov_Desc
   Case gBudgetEquipType.NonGov_Code
      lblCond.Caption = "เครื่องจักรกล" & gBudgetEquipType.NonGov_Desc
   Case Else
      lblCond.Caption = "ไม่สามารถระบุประเภทเงินของเครื่องจักรกลได้"
   End Select
   m_Cancel = True
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   Call EnabledRentGroup(False)
   Call LoadDataEquipStatus
   If mSERVICE_OPTION <> "" Then
      mskOrgCode(0).enabled = False
      cmdOrg(0).enabled = False
      mskOrgCode(1).enabled = False
      cmdOrg(1).enabled = False
      mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
      mskOrgCode(1).Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName(0).Text = gUser.org_name
      txtOrgName(1).Text = gUser.org_name
   End If
   
   'cboStatus.AddItem ""
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ที่มีอยู่"
   cboStatus.AddItem "จำหน่ายแล้ว"
   cboStatus.listindex = 1

   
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

   Screen.MousePointer = m_lMousePointer
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Set frmEMSS128 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

''------------------------------------------------------------------------------------------------
''                                           Grid_Event
''------------------------------------------------------------------------------------------------
'Private Sub grdData_DblClick()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If gGrdHitTest Then
'      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
'      If MyChooseClick Then
'         Me.Hide
'      End If
'   End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle

   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      ElseIf TypeOf obj Is ComboBox Then
         If obj.name <> "cboStatus" Then
            obj.listindex = -1
         Else
            obj.listindex = 1 'ที่มีอยู่
         End If
      End If
   Next obj
   'cboStatus.listindex = 1 'ที่มีอยู่
   Call GridRebind(0)
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Set mArrayDohID = New CgrdArray
Dim fmtCon As JSFmtCondition
Dim fmtCon2 As JSFmtCondition

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
   If mFlagCheckboxInGrid Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 15, jgexAlignCenter)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรหัสกรม", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักร", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สมรรถนะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์ปัจจุบัน", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_STATUS", 1, jgexAlignLeft, , , False)
   m_TotalWidth = 37

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Call mArrayDohID.init(COLL_COUNT)
   If mFlagCheckboxInGrid Then
      Call mCArray.init(CONST_COL_COUNT + 1)
      
   Else
      Call mCArray.init(CONST_COL_COUNT)
   End If
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.ColumnFormat(CONST_DOH_ID + 1) = cfNone
   If mFlagCheckboxInGrid Then
      grdData.Columns(2).Width = 645
      'mCGridEX.ColumnFormat(CONST_CHECKBOX + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_DOH_NO + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_DOH_NO + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_TYPE_NAME + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_CAP_NAME + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_MAKE_NAME + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_LICENSE_NUM + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_CHASSIS_NUM + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_ENGINE_CUR_NUM + 2) = cfNone
      mCGridEx.ColumnFormat(CONST_ORG_NAME + 2) = cfNone
      grdData.AllowEdit = True
   Else
      mCGridEx.ColumnFormat(CONST_DOH_NO + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_DOH_NO + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_TYPE_NAME + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_CAP_NAME + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_EQ_MAKE_NAME + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_LICENSE_NUM + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_CHASSIS_NUM + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_ENGINE_CUR_NUM + 1) = cfNone
      mCGridEx.ColumnFormat(CONST_ORG_NAME + 1) = cfNone
   End If
   
   grdData.Columns(CONST_EQ_TYPE_NAME + 1).Width = 1550
   grdData.Columns(CONST_EQ_CAP_NAME + 1).Width = 2460
   grdData.Columns(CONST_EQ_MAKE_NAME + 1).Width = 2270
   grdData.Columns(CONST_ORG_NAME + 1).Width = 2460

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   

   Set fmtCon = grdData.FmtConditions.Add(CONST_EQ_STATUS + 1, jgexEqual, "I")
   fmtCon.FormatStyle.ForeColor = vbRed
   
   Set fmtCon2 = grdData.FmtConditions.Add(CONST_EQ_STATUS + 1, jgexEqual, "G")
   fmtCon2.FormatStyle.ForeColor = vbRed

   

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mFlagCheckboxInGrid Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
      Me.Hide
   Else
      If Myselect Then
         m_FRMCancel = False
         Unload Me
      Else
         Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   MyChooseClick = False
   
   mArrayDohID.Clear
   ReDim mData(COLL_COUNT - 1) As String
   
   If mCArray.ItemCount <> 0 Then
      
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, CONST_CHECKBOX) = Check_True Then
         ReDim mData(COLL_COUNT) As String
         mData(COLL_DOH_ID) = mCArray.data(i, CONST_DOH_ID)
         mData(COLL_DOH_NO) = mCArray.data(i, CONST_DOH_NO + 1)
         mData(COLL_RENT_GROUP_NAME) = mCArray.data(i, CONST_RENT_GROUP_NAME + 1)
         mArrayDohID.Add (mData)
      End If
   Next i
      
   m_Cancel = False
      
   End If
   
   If mArrayDohID.ItemCount <= 0 Then
         Call GetResMsg(0, " กรุณาเลือก เครื่องจักรกล อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         grdData.SetFocus
         grdData.COL = 1
         GoTo BEFORE_EXIT
   End If
   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function


Private Sub cmdId_Cap_Click()
On Error GoTo ErrHandle
Dim sData As String
Dim frm As frmEMSS131
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateData_id Then
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   Else
      Screen.MousePointer = vbHourglass
      Set frm = New frmEMSS131
      frm.EQ_TYPE_CODE = Trim$(txtDoh_id.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.Show vbModal
         If Not frm.SelectCancel Then
            If Trim$(txtDoh_id.Text) = "" Then
               txtDoh_id.Text = frm.EQ_TYPE_CODE
            End If
            txtEff_id.Text = frm.EQ_CAP_CODE
            txtEff_name.Text = frm.EQ_CAP_NAME
         End If
      End If
      Unload frm
      Screen.MousePointer = vbDefault
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Eng_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtDoh_id.Text = frm.gId
         txtDoh_name.Text = frm.gDesc
         Call EnabledRentGroup(True)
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
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Eng_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnCmdRentGroupClick()
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String
   
   If Not ValidateEng_id(txtDoh_id, txtDoh_name, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS228
   frm.EQ_TYPE_CODE = Trim$(txtDoh_id.Text)
   Load frm
   If frm.LoadFormCancel Then GoTo BEFORE_EXIT
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   txtRentGroupCode.Text = frm.RENT_GROUP_CODE
   txtRentGroupName.Text = frm.RENT_GROUP_NAME
     
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdRentGroupClick")
   Err.Raise gErrhandler.LastErrNo, "OnCmdRentGroupClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdId_Make_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS130
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtMake_id.Text = frm.gBrandId
      txtMake_name.Text = frm.gBrandName
   End If
   Unload frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdId_Make_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   If mFlagCheckboxInGrid Then GoTo BEFORE_EXIT
   If Myselect Then
      Unload Me
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

 Property Get sDOH_ID() As String
 
   sDOH_ID = msDoh_id ' รหัสกรม
   
 End Property

Private Function ValidateData_id() As Boolean
On Error GoTo ErrHandle

   ValidateData_id = False
   
   If Trim$(txtDoh_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblData(0).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtDoh_id.Text) Or Len(Trim$(txtDoh_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblData(0).Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
  
   ValidateData_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function Myselect() As Boolean
On Error GoTo ErrHandle

   Myselect = False
   
   If mCArray.ItemCount > 0 Then
      msDoh_id = mCArray.data(grdData.RowIndex(grdData.row), 0)
      m_Doh_no = mCArray.data(grdData.RowIndex(grdData.row), 1)
      m_EQ_DOH_NO = mCArray.data(grdData.RowIndex(grdData.row), 2)
      License = mCArray.data(grdData.RowIndex(grdData.row), 6)
      m_DISPOSAL_DATE = mCArray.data(grdData.RowIndex(grdData.row), CONST_DISPOSAL_DATE)
      m_Cancel = False
      Myselect = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Myselect")
   Err.Raise gErrhandler.LastErrNo, "Myselect", gErrhandler.LastErrMsg
End Function

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If Myselect Then
         Unload Me
      Else
         Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sYear As String
Dim sRunning As String
Dim sOrgCodeFr As String
Dim sOrgCodeTo As String

Dim isFromSetFocus As Boolean

   ValidateData = False

   sYear = Trim$(txtYear.Text)
   sRunning = Trim$(txtRunning.Text)
   sOrgCodeFr = Replace(Replace(mskOrgCode(0).Text, "_", ""), "-", "")
   sOrgCodeTo = Replace(Replace(mskOrgCode(1).Text, "_", ""), "-", "")
   
   If Len(sOrgCodeFr) = 0 And Len(sOrgCodeTo) = 0 _
      And Len(Trim$(txtDoh_id.Text)) = 0 And Len(Trim$(txtMake_id.Text)) = 0 _
      And Len(Trim$(txtEff_id.Text)) = 0 And Len(sRunning) = 0 _
      And Len(sYear) = 0 And Len(Trim$(txtRegNo.Text)) = 0 _
      And cboEQ_Status.listindex < 1 Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), False, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrgCode(0).enabled Then mskOrgCode(0).SetFocus
      Else
         If mskOrgCode(1).enabled Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   '*********รหัสเครื่องจักร********'
   If Len(Trim$(txtDoh_id.Text)) > 0 Then
      If Not ValidateEng_id(txtDoh_id, txtDoh_name, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
   End If
   
   '************* ยี่ห้อ ************
   If Trim$(txtMake_id.Text) <> "" Then
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If
   
   '************* รหัสสมรรถนะ ************
   If Trim$(txtEff_id.Text) <> "" Then
      If Not ValidateCap_id Then GoTo BEFORE_EXIT
   End If
   
   '************* Running ************
   If sRunning <> "" Then
      If Not IsNumeric(sRunning) Or Len(sRunning) <= 0 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, "Running Number", "ต้องเป็นตัวเลข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRunning.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '************* EQ_YY ************
   If sYear <> "" Then
      If Not IsNumeric(sYear) Or Len(sYear) <> 4 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, "ปีค.ศ.", "ต้องเป็นตัวเลข 4 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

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
   Call EnabledRentGroup(True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateMake_id() As Boolean
On Error GoTo ErrHandle
ValidateMake_id = False

   If txtMake_id.Locked = True Then ValidateMake_id = True: GoTo BEFORE_EXIT

   If Trim$(txtMake_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสยี่ห้อ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtMake_id.Text) Or Len(Trim$(txtMake_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสยี่ห้อ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataMake_id Then
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateMake_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMake_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMake_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateCap_id() As Boolean
On Error GoTo ErrHandle
ValidateCap_id = False

   If txtMake_id.Locked = True Then ValidateCap_id = True: GoTo BEFORE_EXIT

   If Trim$(txtEff_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEff_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtEff_id.Text) Or Len(Trim$(txtEff_id.Text)) <> 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEff_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataCap Then
      mLock.UnlockUI
      txtEff_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateCap_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCap_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateCap_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMake_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   LoadDataMake_id = False
   
   sBrandId = Trim$(txtMake_id.Text)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipMake", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสยี่ห้อ") Then GoTo BEFORE_EXIT

   'Output Data
   txtMake_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")


   LoadDataMake_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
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
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสเครื่องจักร") Then GoTo BEFORE_EXIT
   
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

Private Function LoadDataCap(Optional bNonShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sCode As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

   LoadDataCap = False

   sID = Trim$(txtDoh_id.Text)
   sCode = Trim$(txtEff_id.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipCap", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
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

'  Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

   If bNonShowMsg And Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสสมรรถนะ") Then
      txtEff_name.Text = ""
      GoTo BEFORE_EXIT
   End If
   'Output Data
   txtEff_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   
   LoadDataCap = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCap")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCap", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtOrgName(Index).Text = ""
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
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
   Dim orgCode As String
   Dim orgId As String
   Dim orgSubCode As String
   Dim orgName As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   Call getOrg(orgCode, orgSubCode, orgId, orgName, mskOrgCode(Index))
   mskOrgCode(Index).Text = Format_Org(orgCode & orgSubCode)
   txtOrgName(Index).Text = orgName
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoh_id_Change()
On Error GoTo ErrHandle

   Call EnabledRentGroup(False)
   txtDoh_name.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDoh_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtDoh_id.Text)) > 0 Then
         If Not ValidateEng_id(txtDoh_id, txtDoh_name, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
         
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoh_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEff_id_Change()
On Error GoTo ErrHandle

   txtEff_name.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEff_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEff_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Not ValidateData_id Then
         GoTo BEFORE_EXIT:
      End If
      If Trim$(txtEff_id.Text) <> "" Then
         If Not ValidateCap_id Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEff_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_Change()
On Error GoTo ErrHandle

   txtMake_name.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Trim$(txtMake_id.Text) <> "" Then
         If Not ValidateMake_id Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRegNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRegNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_Change()
On Error GoTo ErrHandle
   
   txtRentGroupName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRentGroupCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If



   If KeyAscii <> "13" Then GoTo BEFORE_EXIT
   
   If Trim$(txtRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtRentGroupCode.Text)) <> 2 Then GoTo BEFORE_EXIT

   If Not ValidateEng_id(txtDoh_id, txtDoh_name, "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT

   If Not ValidateRentGroup(txtRentGroupCode, txtRentGroupName, txtDoh_id, "กลุ่มเครื่องจักรกล") Then GoTo BEFORE_EXIT
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub



Private Sub EnabledRentGroup(value As Boolean)
On Error GoTo ErrHandle
   txtRentGroupCode.Locked = Not value
   cmdRentGroup.enabled = value
   If Not value Then
      txtRentGroupCode.Text = ""
      txtRentGroupName.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledRentGroup")
   Err.Raise gErrhandler.LastErrNo, "EnabledRentGroup", gErrhandler.LastErrMsg
End Sub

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


Private Function LoadDataRent_id(ByRef sRentId As String, sRentName As String, sEquip_ID) As Boolean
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
   sRent_group = Trim$(sRentId)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กลุ่มเครื่องจักรกล") Then GoTo BEFORE_EXIT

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



Private Function LoadDataEquipStatus() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(COL.count) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadDataEquipStatus = False

   Call mCArray_EquipStatus.init(COL.count)
   mCArray_EquipStatus.Clear
   
   cboEQ_Status.Clear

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
   cboEQ_Status.AddItem ""
   mCArray_EquipStatus.Add pData
   For i = 0 To RowCount - 1
      pData(COL.EQUIP_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQUIP_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray_EquipStatus.Add pData
      Call cboEQ_Status.AddItem(pData(COL.EQUIP_STATUS_NAME))
   Next i

   LoadDataEquipStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRegion")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

