VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS243 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "รายละเอียดการแจ้งหนี้และการชำระ  [ACCS243]"
   ClientHeight    =   7440
   ClientLeft      =   570
   ClientTop       =   3045
   ClientWidth     =   11715
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7440
   ScaleWidth      =   11715
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   7185
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11805
      Begin GridEX20.GridEX grdData 
         Height          =   3915
         Left            =   60
         TabIndex        =   11
         Top             =   2565
         Width           =   11565
         _ExtentX        =   20399
         _ExtentY        =   6906
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS243.frx":0000
         FormatStyle(2)  =   "frmACCS243.frx":015C
         FormatStyle(3)  =   "frmACCS243.frx":020C
         FormatStyle(4)  =   "frmACCS243.frx":02C0
         FormatStyle(5)  =   "frmACCS243.frx":0398
         FormatStyle(6)  =   "frmACCS243.frx":0450
         FormatStyle(7)  =   "frmACCS243.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS243.frx":0550
      End
      Begin VB.Frame fraToFile 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   585
         Left            =   1560
         TabIndex        =   25
         Top             =   6510
         Width           =   6645
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1170
            TabIndex        =   28
            Top             =   180
            Width           =   4905
            _ExtentX        =   8652
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Height          =   345
            Left            =   6150
            TabIndex        =   27
            Top             =   150
            Width           =   375
         End
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Height          =   345
            Left            =   90
            TabIndex        =   26
            Top             =   150
            Width           =   1095
         End
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   60
         TabIndex        =   24
         Top             =   6600
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10290
         TabIndex        =   10
         Top             =   6600
         Width           =   1335
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2475
         Left            =   60
         TabIndex        =   1
         Top             =   60
         Width           =   11565
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   1365
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   630
            Width           =   3840
            _ExtentX        =   6773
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
         Begin EMS.SmartTextBox txtRecoupAmt 
            Height          =   315
            Left            =   7695
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   990
            Width           =   2060
            _ExtentX        =   3625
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
         Begin VB.ComboBox cboDocType 
            Height          =   315
            Left            =   1365
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   1350
            Width           =   2265
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2460
            Style           =   1  'Graphical
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   2070
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   4815
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   2070
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   7695
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1710
            Width           =   2060
            _ExtentX        =   3625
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2460
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1710
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   4815
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1710
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10020
            TabIndex        =   3
            Top             =   750
            Width           =   1300
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10020
            TabIndex        =   2
            Top             =   330
            Width           =   1300
         End
         Begin EMS.SmartTextBox txtCredit 
            Height          =   315
            Left            =   7695
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   630
            Width           =   2060
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtDebit 
            Height          =   315
            Left            =   7695
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   270
            Width           =   2060
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtRenter 
            Height          =   315
            Left            =   1365
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   990
            Width           =   3840
            _ExtentX        =   6773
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   3705
            TabIndex        =   14
            Top             =   1710
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1365
            TabIndex        =   15
            Top             =   1710
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtCloseInvAmt 
            Height          =   315
            Left            =   7695
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1350
            Width           =   2060
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtOverAmt 
            Height          =   315
            Left            =   7695
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   2070
            Width           =   2060
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   1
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   3705
            TabIndex        =   30
            Top             =   2070
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   1365
            TabIndex        =   33
            Top             =   2070
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   2040
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   270
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtRecBgYear 
            Height          =   315
            Left            =   4590
            TabIndex        =   43
            Top             =   270
            Width           =   615
            _ExtentX        =   1085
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
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label lblRecBgYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบฯ ที่เงินเข้าคลัง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3200
            TabIndex        =   44
            Top             =   330
            Width           =   1305
         End
         Begin VB.Label lblBudgetYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   42
            Top             =   330
            Width           =   1740
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            Height          =   195
            Left            =   270
            TabIndex        =   39
            Top             =   690
            Width           =   1035
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินที่หักกลบลบหนี้"
            Height          =   195
            Left            =   5730
            TabIndex        =   37
            Top             =   1050
            Width           =   1845
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            Height          =   195
            Left            =   210
            TabIndex        =   36
            Top             =   1410
            Width           =   1080
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   495
            TabIndex        =   34
            Top             =   2130
            Width           =   795
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3420
            TabIndex        =   31
            Top             =   2130
            Width           =   180
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ลดหนี้ (รอถอนคืน)"
            Height          =   195
            Left            =   5430
            TabIndex        =   23
            Top             =   2130
            Width           =   2145
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ปิดใบแจ้งหนี้"
            Height          =   195
            Left            =   5760
            TabIndex        =   20
            Top             =   1410
            Width           =   1815
         End
         Begin VB.Label lblAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่ค้างชำระ"
            Height          =   195
            Left            =   6075
            TabIndex        =   18
            Top             =   1770
            Width           =   1500
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3420
            TabIndex        =   17
            Top             =   1770
            Width           =   180
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   16
            Top             =   1770
            Width           =   840
         End
         Begin VB.Label lblDebit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่แจ้งหนี้"
            Height          =   195
            Left            =   6165
            TabIndex        =   9
            Top             =   330
            Width           =   1410
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อลูกหนี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   660
            TabIndex        =   8
            Top             =   1050
            Width           =   615
         End
         Begin VB.Label lblCredit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่นำส่ง"
            Height          =   195
            Left            =   6345
            TabIndex        =   7
            Top             =   690
            Width           =   1230
         End
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   8220
         Top             =   6600
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
   End
End
Attribute VB_Name = "frmACCS243"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS243"
Private Const SCREEN_ID = "ACCS243"
Private Const TITLE_NAME = "รายละเอียดการแจ้งหนี้และการชำระ"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private clsRpt As clsPrintGrid
Private mErrCode As Long

Private m_BUDGET_YEAR As String
Private m_RENTER_ID As String
Private m_RENT_ORG_ID As String
Private m_YYYY_MM_FR As String
Private m_YYYY_MM_TO As String
Private m_YY_MM_NAME_FR As String
Private m_YY_MM_NAME_TO As String

'Private mAmount As String
'Private mWithdraw As String

Private Enum COL
   C_NO
   C_DOC_TYPE_NAME
   C_DOC_TYPE_DATE
   C_DOC_TYPE_NO
   C_SK_DOC_DATE
   C_SK_DOC_NO
   C_REF_DOC_NO
   C_DEBIT_AMT
   C_CREDIT_AMT
   C_RECOUP_AMT
   C_CLOSE_INV_AMT
   C_REMAIN_AMT
   C_WITHDRAW_AMT
   C_STATUS_NAME
   C_JR_RCP_BG_YEAR
   C_TYPE
   C_COUNT
End Enum

Public Property Let P_BUDGET_YEAR(pValue As String)
   m_BUDGET_YEAR = pValue
   txtBudgetYear.Text = m_BUDGET_YEAR
End Property

Public Property Let P_RENTER_ID(pValue As String)
   m_RENTER_ID = pValue
End Property

Public Property Let P_RENT_ORG_ID(pValue As String)
   m_RENT_ORG_ID = pValue
End Property

Public Property Let P_YYYY_MM_FR(pValue As String)
   m_YYYY_MM_FR = pValue
End Property

Public Property Let P_YYYY_MM_TO(pValue As String)
   m_YYYY_MM_TO = pValue
End Property

Public Property Let P_YY_MM_NAME_FR(pValue As String)
   m_YY_MM_NAME_FR = pValue
End Property

Public Property Let P_YY_MM_NAME_TO(pValue As String)
   m_YY_MM_NAME_TO = pValue
End Property

Public Property Let P_RENTER_NAME(pValue As String)
   txtRenter.Text = pValue
End Property

Public Property Let P_RENT_ORG_NAME(pValue As String)
   txtRentOrgName.Text = pValue
End Property

Public Property Let P_DEBIT(pValue As String)
   txtDebit.Text = pValue
End Property

Public Property Let P_CREDIT(pValue As String)
   txtCredit.Text = pValue
End Property

Public Property Let P_CLOSE_INV_AMT(pValue As String)
   txtCloseInvAmt.Text = pValue
End Property

Public Property Let P_AMOUNT(pValue As String)
   txtAmount.Text = pValue
End Property

Public Property Let P_WITHDRAW(pValue As String)
   txtOverAmt.Text = pValue
End Property

Public Property Let P_RECOUP_AMT(pValue As String)
   txtRecoupAmt.Text = pValue
End Property
'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle
         
   txtRenter.Enabled = False
   txtRenter.TabStop = False
   txtRenter.alignment = vbLeftJustify
   
   txtDebit.Enabled = False
   txtDebit.TabStop = False
   txtDebit.alignment = vbRightJustify
   
   txtCredit.Enabled = False
   txtCredit.TabStop = False
   txtCredit.alignment = vbRightJustify
   
   txtAmount.Enabled = False
   txtAmount.TabStop = False
   txtAmount.alignment = vbRightJustify
   
   txtRecoupAmt.Enabled = False
   txtRecoupAmt.TabStop = False
   txtRecoupAmt.alignment = vbRightJustify
   
   cboDocType.TabStop = True
   
   mskDate(0).Mask = gConstMskDateFormat
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   cmdDate(0).TabStop = True
   
   mskDate(1).Mask = gConstMskDateFormat
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   cmdDate(1).TabStop = True
   
   mskDate(2).Mask = gConstMskDateFormat
   mskDate(2).Enabled = True
   mskDate(2).TabStop = True
   cmdDate(2).TabStop = True
   
   mskDate(3).Mask = gConstMskDateFormat
   mskDate(3).Enabled = True
   mskDate(3).TabStop = True
   cmdDate(3).TabStop = True
   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   grdData.TabStop = True
   cmdExit.TabStop = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtRecBgYear.TabIndex = Index
   Index = Index + 1
   txtRenter.TabIndex = Index
   Index = Index + 1
   txtDebit.TabIndex = Index
   Index = Index + 1
   cboDocType.TabIndex = Index
    Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   txtCredit.TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   txtAmount.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtToFile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Integer
   
   Call InitForm_Style(Me, True, True, True)
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskDate(2).Text = gConstMskDate
   mskDate(3).Text = gConstMskDate
   
   cboDocType.Clear
   cboDocType.AddItem "ใบแจ้งหนี้ค่าเช่า"
   cboDocType.AddItem "ใบเพิ่มหนี้ค่าเช่า"
   cboDocType.AddItem "ใบลดหนี้ค่าเช่า"
   cboDocType.AddItem "ใบแก้ไขรหัสค่าเช่า"
   cboDocType.AddItem "ใบเสร็จรับเงิน"
   cboDocType.AddItem "ทั้งหมด"
   cboDocType.listindex = 5
   
   Call CenterForm(Me)
   
'   If CDbl(Unformat_Money(mAmount)) > 0 Then
'      txtAmount.Text = Format_Money(Abs(mAmount))
'      txtOverAmt.Text = "-"
'   Else
'      txtAmount.Text = "-"
'      txtOverAmt.Text = Format_Money(Abs(mAmount))
'   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันทีหนังสือ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารอ้างอิงเลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่หักกลบลบหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปิดใบแจ้งหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ลดหนี้ (รอถอนคืน)", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้าคลัง", 3, jgexAlignCenter)
'   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
      
   m_TotalWidth = 24
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)

   Call mCArray.Init(COL.C_COUNT)
   
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
      
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskDate(2).Text = gConstMskDate
   mskDate(3).Text = gConstMskDate
   cboDocType.listindex = 5
   txtRecBgYear.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   cmdPrint.Enabled = False
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = vbUnchecked
   txtToFile.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   
   If Not AccValidate_Lengh(txtRecBgYear.Text, lblRecBgYear.Caption, 4, 4, False) Then
      mLock.UnlockUI
      If txtRecBgYear.Visible And txtRecBgYear.Enabled Then
         txtRecBgYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
    If mskDate(0).Text <> gConstMskDate And mskDate(1).Text = gConstMskDate Then
      mskDate(1).Text = mskDate(0).Text
    End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่เอกสาร", "วันที่เอกสาร (ถึง)", False, False, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(2).Text <> gConstMskDate And mskDate(3).Text = gConstMskDate Then
      mskDate(3).Text = mskDate(2).Text
   End If
    
   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่หนังสือ", "วันที่หนังสือ (ถึง)", False, False, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(2).Visible And mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
      Else
         If mskDate(3).Visible And mskDate(3).Enabled Then
            mskDate(3).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sRENT_ORG_ID As String
   Dim sRENTER_ID As String
   Dim sDOC_DATE_FROM As String
   Dim sDOC_DATE_TO As String
   Dim sDocType As String
   Dim sSKDocDateFrom As String
   Dim sSKDocdateTo As String

   LoadData = False
   
   sBUDGET_YEAR = m_BUDGET_YEAR
   sRENT_ORG_ID = m_RENT_ORG_ID
   sRENTER_ID = m_RENTER_ID
   sDOC_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   sDOC_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   sSKDocDateFrom = DateDMY2YMD(mskDate(2).Text)
   sSKDocdateTo = DateDMY2YMD(mskDate(3).Text)
   
   Select Case cboDocType.Text
      Case "ใบแจ้งหนี้ค่าเช่า"
         sDocType = "1"
      Case "ใบเพิ่มหนี้ค่าเช่า"
         sDocType = "2"
      Case "ใบลดหนี้ค่าเช่า"
         sDocType = "3"
      Case "ใบแก้ไขรหัสค่าเช่า"
         sDocType = "4"
      Case "ใบเสร็จรับเงิน"
         sDocType = "5"
      Case "ทั้งหมด"
         sDocType = "0"
      Case Else
         sDocType = "0"
   End Select

   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_FR", m_YYYY_MM_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM_TO", m_YYYY_MM_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", m_RENT_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", Trim$(txtRecBgYear.Text)) Then GoTo BEFORE_EXIT
     
   If sDOC_DATE_FROM <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", sDOC_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sDOC_DATE_TO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDOC_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sSKDocDateFrom <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SK_DOC_DATE_FR", sSKDocDateFrom) Then GoTo BEFORE_EXIT
   End If
   
   If sSKDocdateTo <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SK_DOC_DATE_TO", sSKDocdateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A2_SrhRentRcpDtl", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

'   RowCount = val(SASDGetValue(gSaSc, rcode, "REC_COUNT"))
'
'   Set cls = New clsPipeData
'   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode) Then
'      GoTo BEFORE_EXIT
'   End If
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_DOC_TYPE_NAME, "DOC_TYPE_NAME")
   Call cls.SetValue(COL.C_DOC_TYPE_DATE, "DOC_TYPE_DATE")
   Call cls.SetValue(COL.C_DOC_TYPE_NO, "DOC_TYPE_NO")
   Call cls.SetValue(COL.C_SK_DOC_DATE, "SK_DOC_DATE")
   Call cls.SetValue(COL.C_SK_DOC_NO, "SK_DOC_NO")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL.C_CREDIT_AMT, "CREDIT_AMT")
   Call cls.SetValue(COL.C_RECOUP_AMT, "RECOUP_AMT")
   Call cls.SetValue(COL.C_CLOSE_INV_AMT, "CLOSE_INV_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.C_WITHDRAW_AMT, "WITHDRAW_AMT")
   Call cls.SetValue(COL.C_STATUS_NAME, "STATUS_NAME")
   Call cls.SetValue(COL.C_JR_RCP_BG_YEAR, "JR_RCP_BG_YEAR")
   Call cls.SetValue(COL.C_TYPE, "TYPE")
   
   For i = 0 To RowCount - 1
'      Call cls.SetValue(i, "RECORD")
      
      pData(COL.C_NO) = i + 1
      pData(COL.C_DOC_TYPE_NAME) = cls.GetValue(COL.C_DOC_TYPE_NAME)
      pData(COL.C_DOC_TYPE_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_TYPE_DATE))
      pData(COL.C_DOC_TYPE_NO) = cls.GetValue(COL.C_DOC_TYPE_NO)
      pData(COL.C_SK_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_SK_DOC_DATE))
      pData(COL.C_SK_DOC_NO) = cls.GetValue(COL.C_SK_DOC_NO)
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pData(COL.C_DEBIT_AMT) = Format_Money(cls.GetValue(COL.C_DEBIT_AMT))
      pData(COL.C_CREDIT_AMT) = Format_Money(cls.GetValue(COL.C_CREDIT_AMT))
      pData(COL.C_RECOUP_AMT) = Format_Money(cls.GetValue(COL.C_RECOUP_AMT))
      pData(COL.C_CLOSE_INV_AMT) = Format_Money(cls.GetValue(COL.C_CLOSE_INV_AMT))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_REMAIN_AMT))
      pData(COL.C_WITHDRAW_AMT) = Format_Money(cls.GetValue(COL.C_WITHDRAW_AMT))
      pData(COL.C_STATUS_NAME) = cls.GetValue(COL.C_STATUS_NAME)
      pData(COL.C_JR_RCP_BG_YEAR) = cls.GetValue(COL.C_JR_RCP_BG_YEAR)
      
      mCArray.Add pData
   Next i
      
   LoadData = True
   
   mLock.UnlockUI
   cmdPrint.Enabled = True
   chkToFile.Enabled = True
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboDocType_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   
   If chkToFile.value = vbChecked Then
      txtToFile.Locked = False
      cmdToFile.Enabled = True
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      txtToFile.Locked = True
      cmdToFile.Enabled = False
      txtToFile.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
   If mskDate(0).Visible And mskDate(0).Enabled Then
      mskDate(0).SetFocus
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim sCondition As String
   
   Load frmPreview
   
   Set clsRpt = New clsPrintGrid
   Set clsRpt.VSPrinter = frmPreview.mSVSP
   Set clsRpt.initGrid = mCGridEx
   clsRpt.set_SCREEN_ID = SCREEN_ID
   clsRpt.set_TITLE_NAME = TITLE_NAME
   clsRpt.SET_ORIENTATION = orLandscape
   clsRpt.ColumnFormat = "2|4|4|4|4|4|4|4|4|4|4|4|4|3|3"
               
   sCondition = "เงื่อนไข: ศูนย์ฯ ผู้ให้เช่า: " & txtRentOrgName.Text & ", ชื่อลูกหนี้: " & txtRenter.Text
   
   If m_YY_MM_NAME_FR <> "" Then
      sCondition = sCondition & ", ค่าเช่าประจำเดือน:" & m_YY_MM_NAME_FR
      If m_YY_MM_NAME_TO <> "" Then
         sCondition = sCondition & " ถึง " & m_YY_MM_NAME_TO
      End If
   End If
   
   If cboDocType.listindex <> 5 Then
      sCondition = sCondition & ", ประเภทเอกสาร" & cboDocType.Text
   End If
            
   If mskDate(0).Text <> gConstMskDate Then
      sCondition = sCondition & ", วันที่เอกสาร " & mskDate(0).Text
      If mskDate(0).Text <> mskDate(1).Text Then
         sCondition = sCondition & " ถึง " & mskDate(1).Text
      End If
   End If
   
    If mskDate(2).Text <> gConstMskDate Then
      sCondition = sCondition & ", วันที่หนังสือ " & mskDate(2).Text
      If mskDate(2).Text <> mskDate(3).Text Then
         sCondition = sCondition & " ถึง " & mskDate(3).Text
      End If
   End If
   
   If Trim$(txtRecBgYear.Text) <> "" Then
        sCondition = sCondition & ", " & lblRecBgYear.Caption & " " & Trim$(txtRecBgYear.Text)
   End If
   
   clsRpt.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not clsRpt.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   If grdData.Visible And grdData.Enabled Then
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData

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

'==================================== Button ====================================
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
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

Private Sub txtRecBgYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRecBgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


