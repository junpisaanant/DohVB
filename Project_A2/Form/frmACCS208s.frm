VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmACCS208s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3915
   ClientLeft      =   45
   ClientTop       =   780
   ClientWidth     =   8355
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3915
   ScaleWidth      =   8355
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   60
      TabIndex        =   17
      Top             =   3510
      Width           =   1275
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   7050
      TabIndex        =   16
      Top             =   3510
      Width           =   1275
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   3465
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8325
      Begin VB.ComboBox cboOrgTask 
         Height          =   315
         Left            =   4845
         Style           =   2  'Dropdown List
         TabIndex        =   59
         Top             =   1950
         Width           =   1980
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   7
         Left            =   7830
         Style           =   1  'Graphical
         TabIndex        =   56
         Top             =   1590
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   6
         Left            =   5970
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   1590
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   5
         Left            =   7830
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   1230
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   4
         Left            =   5970
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   1230
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7830
         Style           =   1  'Graphical
         TabIndex        =   45
         Top             =   870
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5970
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   870
         Width           =   375
      End
      Begin EMS.SmartTextBox txtRentYear 
         Height          =   315
         Left            =   6705
         TabIndex        =   39
         Top             =   150
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   2575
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
      Begin VB.ComboBox cboMonth 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   4845
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   150
         Width           =   1485
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2100
         TabIndex        =   35
         Top             =   150
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   2999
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
      Begin EMS.SmartTextBox txtRentOrgName 
         Height          =   315
         Left            =   2535
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   2670
         Width           =   3360
         _ExtentX        =   5927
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
      Begin VB.CommandButton cmdRentOrg 
         Caption         =   "..."
         Height          =   335
         Left            =   2140
         TabIndex        =   32
         Top             =   2640
         Width           =   375
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   335
         Left            =   2140
         TabIndex        =   25
         Top             =   3000
         Width           =   375
      End
      Begin VB.ComboBox cboDccDocType 
         Height          =   315
         Left            =   1455
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1950
         Width           =   1980
      End
      Begin VB.CommandButton cmdRenterCode 
         Caption         =   "..."
         Height          =   320
         Left            =   4185
         TabIndex        =   18
         Top             =   2310
         Width           =   375
      End
      Begin VB.ComboBox cboRenterType 
         Height          =   315
         Left            =   1455
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   2310
         Width           =   1980
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   7830
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   510
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   5970
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   510
         Width           =   375
      End
      Begin VB.ComboBox cboStepFlag 
         Height          =   315
         Left            =   6555
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   3030
         Width           =   1545
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1455
         TabIndex        =   4
         Top             =   870
         Width           =   1995
         _ExtentX        =   3519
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
      Begin EMS.SmartTextBox txtDccDocNo 
         Height          =   315
         Left            =   1455
         TabIndex        =   5
         Top             =   510
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   3
         Left            =   6705
         TabIndex        =   7
         Top             =   510
         Width           =   1095
         _ExtentX        =   1931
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
         Index           =   2
         Left            =   4845
         TabIndex        =   8
         Top             =   510
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   3450
         TabIndex        =   19
         Top             =   2310
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   4590
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   2310
         Width           =   3510
         _ExtentX        =   6191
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
      Begin EMS.SmartTextBox txtRefInvDocNo 
         Height          =   315
         Left            =   1455
         TabIndex        =   22
         Top             =   1230
         Width           =   1995
         _ExtentX        =   3519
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
         FixLength       =   -1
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
         Left            =   2535
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   3030
         Width           =   3360
         _ExtentX        =   5927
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Left            =   1455
         TabIndex        =   27
         Top             =   3030
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRefDocNo 
         Height          =   315
         Left            =   1455
         TabIndex        =   28
         Top             =   1590
         Width           =   1995
         _ExtentX        =   3519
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
         FixLength       =   -1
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
      Begin MSMask.MaskEdBox mskRentOrgCode 
         Height          =   300
         Left            =   1455
         TabIndex        =   31
         Top             =   2670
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
         Left            =   4845
         TabIndex        =   42
         Top             =   870
         Width           =   1095
         _ExtentX        =   1931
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
         Left            =   6705
         TabIndex        =   43
         Top             =   870
         Width           =   1095
         _ExtentX        =   1931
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
         Index           =   4
         Left            =   4845
         TabIndex        =   48
         Top             =   1230
         Width           =   1095
         _ExtentX        =   1931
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
         Left            =   6705
         TabIndex        =   49
         Top             =   1230
         Width           =   1095
         _ExtentX        =   1931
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
         Index           =   6
         Left            =   4845
         TabIndex        =   53
         Top             =   1590
         Width           =   1095
         _ExtentX        =   1931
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
         Index           =   7
         Left            =   6705
         TabIndex        =   54
         Top             =   1590
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label labOrgTask 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทงาน"
         Height          =   195
         Left            =   3780
         TabIndex        =   58
         Top             =   2010
         Width           =   975
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   6420
         TabIndex        =   57
         Top             =   1643
         Width           =   225
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่หนังสืออ้างอิง"
         Height          =   195
         Left            =   3570
         TabIndex        =   52
         Top             =   1650
         Width           =   1185
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   6420
         TabIndex        =   47
         Top             =   923
         Width           =   225
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสารอ้างอิง"
         Height          =   195
         Left            =   3525
         TabIndex        =   46
         Top             =   1283
         Width           =   1245
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   6360
         TabIndex        =   41
         Top             =   1283
         Width           =   285
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่หนังสือ"
         Height          =   195
         Left            =   3885
         TabIndex        =   40
         Top             =   930
         Width           =   885
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ปี"
         Height          =   195
         Left            =   6450
         TabIndex        =   38
         Top             =   210
         Width           =   195
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำเดือน"
         Height          =   195
         Left            =   3495
         TabIndex        =   36
         Top             =   210
         Width           =   1275
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   150
         TabIndex        =   34
         Top             =   210
         Width           =   1815
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
         Height          =   195
         Left            =   120
         TabIndex        =   30
         Top             =   2730
         Width           =   1245
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสืออ้างอิง"
         Height          =   195
         Left            =   120
         TabIndex        =   29
         Top             =   1650
         Width           =   1245
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้ออกใบแจ้งหนี้"
         Height          =   195
         Left            =   270
         TabIndex        =   24
         Top             =   3090
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารอ้างอิงเลขที่"
         Height          =   195
         Left            =   75
         TabIndex        =   23
         Top             =   1290
         Width           =   1290
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทเอกสาร"
         Height          =   195
         Left            =   285
         TabIndex        =   15
         Top             =   2010
         Width           =   1080
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เช่า"
         Height          =   195
         Left            =   1005
         TabIndex        =   14
         Top             =   2370
         Width           =   360
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   480
         TabIndex        =   13
         Top             =   570
         Width           =   885
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสือ"
         Height          =   195
         Left            =   525
         TabIndex        =   12
         Top             =   930
         Width           =   840
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3930
         TabIndex        =   11
         Top             =   570
         Width           =   840
      End
      Begin VB.Label lblEndDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6465
         TabIndex        =   10
         Top             =   570
         Width           =   180
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ขั้นตอน"
         Height          =   225
         Left            =   5985
         TabIndex        =   9
         Top             =   3075
         Width           =   525
      End
   End
End
Attribute VB_Name = "frmACCS208s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mYEAR_MONTH As String
Private mOrgID As String
Private mSpId As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String
Private mSelect As Boolean
Private bFromLoad As Boolean
Private mMP As Long
Private mClsOrg As clsOrg
Private mClsRentOrg As clsOrg
Private Const TITLE_NAME As String = "ค้นหาใบเพิ่มหนี้ / ลดหนี้ / แก้ไขรหัสค่าเช่า"
Private Const MODULE_NAME As String = "frmACCS208s"
Private Const SCREEN_ID As String = "ACCS208s"
Private mLock As ClsLockUI
Private m_OPTION_STATUS As Boolean
Private mCancel As Boolean


'วันที่เอกสารจาก - ถึง
Private sDOC_DATE_FR As String
Private sDOC_DATE_TO As String
'วันที่หนังสือจาก - ถึง
Private sSK_DATE_FR As String
Private sSK_DATE_TO As String
'วันที่เอกสารอ้างอิงจาก - ถึง
Private sINV_DATE_FR As String
Private sINV_DATE_TO As String
'วันที่หนังสืออ้างอิงจาก - ถึง
Private sSK_INV_DATE_FR As String
Private sSK_INV_DATE_TO As String

Private sORG_TASK As String
Private sDCC_DOC_NO As String
Private sDOC_NO As String
Private sDCC_DOC_TYPE As String
Private sORG_ID As String
Private sRENTER_ID As String
Private sREF_INV_DOC_NO As String
Private sREF_DOC_NO As String
Private sBUDGET_YEAR As String
Private sRENT_MONTH As String
Private sRENT_YEAR As String
Private sRENT_ORG_ID As String
Private sSTEP_FLAG As String

'Public Property Let pSK_DATE_FR(val As String)
'   sSK_DATE_FR = val
'End Property
'
'Public Property Let pSK_DATE_TO(val As String)
'   sSK_DATE_TO = val
'End Property

Public Property Let pDCC_DOC_NO(val As String)
   sDCC_DOC_NO = val
End Property

Public Property Let pDOC_NO(val As String)
   sDOC_NO = val
End Property

Public Property Let pORG_ID(val As String)
   sORG_ID = val
End Property

Public Property Let pRENTER_ID(val As String)
   sRENTER_ID = val
End Property

Public Property Let pSTEP_FLAG(val As String)
   sSTEP_FLAG = val
End Property

Public Property Let pBUDGET_YEAR(val As String)
   sBUDGET_YEAR = val
End Property

Public Property Let pRENT_MONTH(val As String)
   sRENT_MONTH = val
End Property

Public Property Let pRENT_YEAR(val As String)
   sRENT_YEAR = val
End Property

Public Property Let pRENT_ORG_ID(val As String)
   sRENT_ORG_ID = val
End Property

Public Property Get pREF_INV_DOC_NO() As String
   pREF_INV_DOC_NO = sREF_INV_DOC_NO
End Property

Public Property Get pREF_DOC_NO() As String
   pREF_DOC_NO = sREF_DOC_NO
End Property

Public Property Get pDOC_DATE_FR() As String
   pDOC_DATE_FR = sDOC_DATE_FR
End Property

Public Property Get pDOC_DATE_TO() As String
   pDOC_DATE_TO = sDOC_DATE_TO
End Property

Public Property Get pSK_DATE_FR() As String
   pSK_DATE_FR = sSK_DATE_FR
End Property

Public Property Get pSK_DATE_TO() As String
   pSK_DATE_TO = sSK_DATE_TO
End Property

Public Property Get pINV_DATE_FR() As String
   pINV_DATE_FR = sINV_DATE_FR
End Property

Public Property Get pINV_DATE_TO() As String
   pINV_DATE_TO = sINV_DATE_TO
End Property

Public Property Get pSK_INV_DATE_FR() As String
   pSK_INV_DATE_FR = sSK_INV_DATE_FR
End Property

Public Property Get pSK_INV_DATE_TO() As String
   pSK_INV_DATE_TO = sSK_INV_DATE_TO
End Property

Public Property Get pORG_TASK() As String
   pORG_TASK = sORG_TASK
End Property

Public Property Get pDCC_DOC_NO() As String
   pDCC_DOC_NO = sDCC_DOC_NO
End Property

Public Property Get pDCC_DOC_TYPE() As String
   pDCC_DOC_TYPE = sDCC_DOC_TYPE
End Property

Public Property Get pDOC_NO() As String
   pDOC_NO = sDOC_NO
End Property

Public Property Get pORG_ID() As String
   pORG_ID = sORG_ID
End Property

Public Property Get pRENTER_ID() As String
   pRENTER_ID = sRENTER_ID
End Property

Public Property Get pSTEP_FLAG() As String
   pSTEP_FLAG = sSTEP_FLAG
End Property

Public Property Get pBUDGET_YEAR() As String
   pBUDGET_YEAR = sBUDGET_YEAR
End Property

Public Property Get pRENT_MONTH() As String
   pRENT_MONTH = sRENT_MONTH
End Property

Public Property Get pRENT_YEAR() As String
   pRENT_YEAR = sRENT_YEAR
End Property

Public Property Get pRENT_ORG_ID() As String
   pRENT_ORG_ID = sRENT_ORG_ID
End Property

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle

txtRenterCode.tag = ""
txtRenterCode.Text = ""
txtRenterName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
      mCancel = True
     Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
Dim i As Long

   i = 0
   txtBudgetYear.TabIndex = i:  i = i + 1
   cboMonth.TabIndex = i:  i = i + 1
   txtRentYear.TabIndex = i:  i = i + 1
   txtDccDocNo.TabIndex = i: txtDccDocNo.MaxLength = 20:    i = i + 1
   mskDate(2).TabIndex = i:   i = i + 1
   cmdDate(2).TabIndex = i:   i = i + 1
   mskDate(3).TabIndex = i:   i = i + 1
   cmdDate(3).TabIndex = i:   i = i + 1
   txtDocNo.TabIndex = i: txtDocNo.MaxLength = 20:   i = i + 1
   mskDate(0).TabIndex = i:   i = i + 1
   cmdDate(0).TabIndex = i:   i = i + 1
   mskDate(1).TabIndex = i:   i = i + 1
   cmdDate(1).TabIndex = i:   i = i + 1
   txtRefInvDocNo.TabIndex = i: txtRefInvDocNo.MaxLength = 20:   i = i + 1
   mskDate(4).TabIndex = i:   i = i + 1
   cmdDate(4).TabIndex = i:   i = i + 1
   mskDate(5).TabIndex = i:   i = i + 1
   cmdDate(5).TabIndex = i:   i = i + 1
   txtRefDocNo.TabIndex = i: txtRefDocNo.MaxLength = 20:   i = i + 1
   mskDate(6).TabIndex = i:   i = i + 1
   cmdDate(6).TabIndex = i:   i = i + 1
   mskDate(7).TabIndex = i:   i = i + 1
   cmdDate(7).TabIndex = i:   i = i + 1
   cboDccDocType.TabIndex = i:   i = i + 1
   cboOrgTask.TabIndex = i:   i = i + 1
   cboRenterType.TabIndex = i:   i = i + 1
   txtRenterCode.TabIndex = i: txtRenterCode.MaxLength = 5:   i = i + 1
   cmdRenterCode.TabIndex = i:   i = i + 1
   txtRenterName.TabIndex = i:   i = i + 1
   mskRentOrgCode.TabIndex = i:   i = i + 1
   cmdRentOrg.TabIndex = i:   i = i + 1
   txtRentOrgName.TabIndex = i:   i = i + 1
   mskOrgCode.TabIndex = i:   i = i + 1
   cmdOrg.TabIndex = i:   i = i + 1
   txtOrgName.TabIndex = i:   i = i + 1
   cboStepFlag.TabIndex = i:   i = i + 1
   cmdSearch.TabIndex = i:   i = i + 1
   cmdCancel.TabIndex = i:   i = i + 1
   
   cboStepFlag.listindex = 0
   Call SetDefault
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub cmdRenterCode_Click()
On Error GoTo ErrHandle
   
   Call OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenterCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskRentOrgCode, txtRentOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   Dim err As Enum_ErrorType
   Dim sMonth As String
   
   If Trim$(txtBudgetYear.Text) = "" Then
      MsgBox GetMsg(Missing_Data, Label11.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth, sMonth)
      sMonth = Format$(val(sMonth), "00")
      If txtRentYear.Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear.Visible And txtRentYear.Enabled Then
                     txtRentYear.SetFocus
                  End If
                  GoTo BEFORE_EXIT
      End If
   End If
   
   If txtRentYear.Text <> "" And Len(txtRentYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If ChkSetFocus(txtRentYear) Then txtRentYear.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If Len(txtDccDocNo.Text) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เอกสารเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If ChkSetFocus(txtDccDocNo) Then txtDccDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่เอกสาร", "วันที่เอกสาร (ถึง)", False, False, , err) Then
      mLock.UnlockUI
      If err = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(2)) Then mskDate(2).SetFocus
      Else
         If ChkSetFocus(mskDate(3)) Then mskDate(3).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่หนังสือ", "วันที่หนังสือ (ถึง)", False, False, , err) Then
      mLock.UnlockUI
      If err = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(0)) Then mskDate(0).SetFocus
      Else
         If ChkSetFocus(mskDate(1)) Then mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(4), mskDate(5), "วันที่เอกสารอ้างอิง", "วันที่เอกสารอ้างอิง (ถึง)", False, False, , err) Then
      mLock.UnlockUI
      If err = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(4)) Then mskDate(4).SetFocus
      Else
         If ChkSetFocus(mskDate(5)) Then mskDate(5).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(6), mskDate(7), "วันที่หนังสืออ้างอิง", "วันที่หนังสืออ้างอิง (ถึง)", False, False, , err) Then
      mLock.UnlockUI
      If err = ERR_TYPE_FROM Then
         If ChkSetFocus(mskDate(6)) Then mskDate(6).SetFocus
      Else
         If ChkSetFocus(mskDate(7)) Then mskDate(7).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtDocNo.Text) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่หนังสือ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If ChkSetFocus(txtDocNo) Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRenterCode.Text <> "" And txtRenterName.Text = "" Then
      If Not E2_GetRenter(txtRenterCode, txtRenterName, cboRenterType, False) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ผู้เช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If ChkSetFocus(txtRenterCode) Then txtRenterCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not gUser.IsOrgCenter Then
      If mskOrgCode.Text <> "240-00" And mskOrgCode.Text <> Format_Org(gUser.org_fullcode) And mskOrgCode.Text <> gConstOrgFormat Then
         Call GetResMsg(0, "สามารถค้นหาข้อมูลได้เฉพาะใบแจ้งหนี้ที่หน่วยงาน " & Format_Org(gUser.org_fullcode) & " เป็นผู้บันทึก และที่หน่วยงาน 240-00 บันทึกให้เท่านั้น", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If ChkSetFocus(mskOrgCode) Then mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskRentOrgCode.Text <> gConstOrgFormat And txtRentOrgName.Text = "" Then
      Set mClsRentOrg = New clsOrg
      If Not GetOrg_Acc(mClsRentOrg, mskRentOrgCode) Then
         mLock.UnlockUI
         If ChkSetFocus(mskRentOrgCode) Then mskRentOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskOrgCode.Text <> gConstOrgFormat And txtOrgName.Text = "" Then
      Set mClsOrg = New clsOrg
      If Not GetOrg_Acc(mClsOrg, mskOrgCode) Then
         mLock.UnlockUI
         If ChkSetFocus(mskOrgCode) Then mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   'วันที่เอกสารจาก - ถึง
   sDOC_DATE_FR = DateDMY2YMD(mskDate(2).Text)
   sDOC_DATE_TO = DateDMY2YMD(mskDate(3).Text)
   'วันที่หนังสือจาก - ถึง
   sSK_DATE_FR = DateDMY2YMD(mskDate(0).Text)
   sSK_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   'วันทีเอกสารอ้างอิงจาก - ถึง
   sINV_DATE_FR = DateDMY2YMD(mskDate(4).Text)
   sINV_DATE_TO = DateDMY2YMD(mskDate(5).Text)
    'วันที่หนังสืออ้างอิงจาก - ถึง
   sSK_INV_DATE_FR = DateDMY2YMD(mskDate(6).Text)
   sSK_INV_DATE_TO = DateDMY2YMD(mskDate(7).Text)
   
   sDCC_DOC_NO = Trim$(txtDccDocNo.Text)
   sDOC_NO = Trim$(txtDocNo.Text)
   sORG_ID = mskOrgCode.tag
   sRENTER_ID = txtRenterCode.tag
   sSTEP_FLAG = GetStepFlag(cboStepFlag.Text)
   sREF_INV_DOC_NO = txtRefInvDocNo.Text
   sREF_DOC_NO = txtRefDocNo.Text
   sBUDGET_YEAR = Trim$(txtBudgetYear.Text)
   sRENT_MONTH = sMonth
   sRENT_YEAR = Trim$(txtRentYear.Text)
   sRENT_ORG_ID = mskRentOrgCode.tag
   
   Select Case cboDccDocType.listindex
      Case 0: sDCC_DOC_TYPE = ""
      Case 1: sDCC_DOC_TYPE = "DN"
      Case 2: sDCC_DOC_TYPE = "CN"
      Case 3: sDCC_DOC_TYPE = "CC"
      Case Else: sDCC_DOC_TYPE = ""
   End Select
   
   Select Case cboOrgTask.listindex
      Case 0: sORG_TASK = ""
      Case 1: sORG_TASK = "B"   ' งานบำรุง
      Case 2: sORG_TASK = "K"   ' งานก่อสร้าง
      Case Else: sORG_TASK = ""
   End Select


   mCancel = False
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.tag = SCREEN_ID
   Me.Caption = TITLE_NAME & " [" & (SCREEN_ID) & "]"
   Call InitForm_Style(Me, True, True)
   bFromLoad = True
   
    Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
'   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
'   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   
   Call initCombo
   Call SetTabIndex
   mCancel = True
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskOrgCode_Click()
On Error GoTo ErrHandle
   
   txtRenterName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Click")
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



Private Sub initCombo()
On Error GoTo ErrHandle

   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.listindex = 0
   
   cboDccDocType.Clear
   cboDccDocType.AddItem "ทั้งหมด"
   cboDccDocType.AddItem "เพิ่มหนี้ค่าเช่า"
   cboDccDocType.AddItem "ลดหนี้ค่าเช่า"
   cboDccDocType.AddItem "แก้ไขรหัสค่าเช่า"
   cboDccDocType.listindex = 0
   
   cboOrgTask.Clear
   cboOrgTask.AddItem "ทั้งหมด"
   cboOrgTask.AddItem "งานบำรุง"
   cboOrgTask.AddItem "งานก่อสร้าง"
   cboOrgTask.listindex = 0

   cboMonth.Clear
   Call LoadComboMonth(cboMonth)
   Call cboMonth.AddItem("", 0)

   Call LoadComboStepFlag(cboStepFlag)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub
   

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsOrg = New clsOrg
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsOrg, mskOrgCode)
   txtOrgName.Text = mClsOrg.org_name
   
      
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

Private Sub mskRentOrgCode_Change()
On Error GoTo ErrHandle
   
   txtRentOrgName.Text = ""
   mskRentOrgCode.tag = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskRentOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskRentOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsRentOrg = New clsOrg
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsRentOrg, mskRentOrgCode)
   txtRentOrgName.Text = mClsRentOrg.org_name
   
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskRentOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle
   txtRenterName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call E2_GetRenter(txtRenterCode, txtRenterName, cboRenterType)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetCboRenterTypeCode() As String
   Select Case cboRenterType.listindex
      Case 0: GetCboRenterTypeCode = RENTER_TYPE_CODE_A
      Case 1: GetCboRenterTypeCode = RENTER_TYPE_CODE_B
      Case 2: GetCboRenterTypeCode = RENTER_TYPE_CODE_C
      Case 3: GetCboRenterTypeCode = RENTER_TYPE_CODE_D
   End Select
End Function


Private Sub SetDefault()
On Error GoTo ErrHandle
  
   mskOrgCode.Text = Format_Org(gUser.org_fullcode)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   txtBudgetYear.Text = gUser.Default_Budget_Year
    
   If gUser.ORG_CENTER = "N" Then
      mskRentOrgCode.Text = Format_Org(gUser.org_fullcode)
      mskRentOrgCode.tag = gUser.ORG_ID
      txtRentOrgName.Text = gUser.org_name
      mskRentOrgCode.Enabled = False
      cmdRentOrg.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefault")
   err.Raise gErrhandler.LastErrNo, "SetDefault", gErrhandler.LastErrMsg
End Sub
