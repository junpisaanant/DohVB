VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA17 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "&H00E0E0E0&"
   ClientHeight    =   7575
   ClientLeft      =   465
   ClientTop       =   1020
   ClientWidth     =   12120
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7575
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8955
      TabIndex        =   39
      Top             =   6660
      Width           =   1335
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      Height          =   465
      Left            =   30
      TabIndex        =   30
      Top             =   6060
      Width           =   11640
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9600
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   90
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
         Left            =   6720
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   90
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
         Left            =   3600
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   90
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
         Left            =   960
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   90
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5940
         TabIndex        =   38
         Top             =   90
         Width           =   675
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8610
         TabIndex        =   37
         Top             =   90
         Width           =   885
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2850
         TabIndex        =   36
         Top             =   90
         Width           =   645
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   420
         TabIndex        =   35
         Top             =   90
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   2910
      TabIndex        =   29
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5730
      TabIndex        =   19
      Top             =   6660
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   15
      TabIndex        =   6
      Top             =   0
      Width           =   11700
      Begin VB.Frame Frame3 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Caption         =   "Frame3"
         Height          =   4095
         Left            =   120
         TabIndex        =   8
         Top             =   1110
         Width           =   11445
         Begin GridEX20.GridEX grdData 
            Height          =   3915
            Left            =   90
            TabIndex        =   40
            Top             =   90
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   6906
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSA17.frx":0000
            FormatStyle(2)  =   "frmEMSSA17.frx":015C
            FormatStyle(3)  =   "frmEMSSA17.frx":020C
            FormatStyle(4)  =   "frmEMSSA17.frx":02C0
            FormatStyle(5)  =   "frmEMSSA17.frx":0398
            FormatStyle(6)  =   "frmEMSSA17.frx":0450
            FormatStyle(7)  =   "frmEMSSA17.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA17.frx":0550
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "วันที่ทำใบเบิก"
         Height          =   1215
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   11415
         Begin VB.ComboBox cboPeriod 
            Height          =   315
            Left            =   5738
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   60
            Width           =   645
         End
         Begin VB.CommandButton cmdFindBudgetYear 
            Caption         =   "..."
            Height          =   300
            Left            =   3360
            TabIndex        =   14
            Top             =   67
            Width           =   345
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   2535
            TabIndex        =   13
            Top             =   60
            Width           =   765
            _ExtentX        =   1349
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   2535
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   420
            Width           =   765
            _ExtentX        =   1349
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
         Begin EMS.SmartTextBox txtSummaryDate 
            Height          =   315
            Left            =   8070
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   60
            Width           =   1095
            _ExtentX        =   1931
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
            Left            =   3360
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   420
            Width           =   5805
            _ExtentX        =   10239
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
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เมื่อวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7365
            TabIndex        =   12
            Top             =   120
            Width           =   585
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1200
            TabIndex        =   11
            Top             =   420
            Width           =   1260
         End
         Begin VB.Label lblPeriod 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำงวดที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4860
            TabIndex        =   10
            Top             =   120
            Width           =   810
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1590
            TabIndex        =   9
            Top             =   120
            Width           =   870
         End
      End
      Begin EMS.SmartTextBox txtReporterPos 
         Height          =   315
         Left            =   1200
         TabIndex        =   20
         Top             =   5670
         Width           =   2070
         _ExtentX        =   3651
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
      Begin EMS.SmartTextBox txtAuditorPos 
         Height          =   315
         Left            =   4800
         TabIndex        =   21
         Top             =   5670
         Width           =   2055
         _ExtentX        =   3625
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
      Begin EMS.SmartTextBox txtHeadOffPos 
         Height          =   315
         Left            =   8760
         TabIndex        =   22
         Top             =   5670
         Width           =   2055
         _ExtentX        =   3625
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
      Begin EMS.ComboSelect cboReporter 
         Height          =   315
         Left            =   1200
         TabIndex        =   41
         Top             =   5310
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
      Begin EMS.ComboSelect cboAuditor 
         Height          =   315
         Left            =   4800
         TabIndex        =   42
         Top             =   5310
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
      Begin EMS.ComboSelect cboHeadOff 
         Height          =   315
         Left            =   8760
         TabIndex        =   43
         Top             =   5310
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
      Begin VB.Label lblHeaderPos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00D1F1F0&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8055
         TabIndex        =   28
         Top             =   5730
         Width           =   600
      End
      Begin VB.Label lblHeaderName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00D1F1F0&
         BackStyle       =   0  'Transparent
         Caption         =   "หัวหน้าหน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7470
         TabIndex        =   27
         Top             =   5370
         Width           =   1185
      End
      Begin VB.Label lblApproverPos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00D1F1F0&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4095
         TabIndex        =   26
         Top             =   5730
         Width           =   600
      End
      Begin VB.Label lblReporterPos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00D1F1F0&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   495
         TabIndex        =   25
         Top             =   5730
         Width           =   600
      End
      Begin VB.Label lblApproverName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00D1F1F0&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ตรวจสอบ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3930
         TabIndex        =   24
         Top             =   5370
         Width           =   765
      End
      Begin VB.Label lblReporterName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00D1F1F0&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้รายงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   450
         TabIndex        =   23
         Top             =   5370
         Width           =   645
      End
   End
   Begin VB.CommandButton cmdSummary 
      Caption         =   "สรุป"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelSummary 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   1500
      TabIndex        =   1
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10365
      TabIndex        =   3
      Top             =   7110
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10365
      TabIndex        =   4
      Top             =   6660
      Width           =   1335
   End
   Begin VB.Label lblStatus 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00C00000&
      Height          =   195
      Left            =   9180
      TabIndex        =   5
      Top             =   840
      Width           =   45
   End
End
Attribute VB_Name = "frmEMSSA17"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As New clsLockUI
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSSA17"
Private Const TITLE_NAME = "การสรุปวัสดุสำนักงานประจำงวด"
Private Const SCREEN_ID = "EMSSA17"

Public Event UnloadForm()

Private Enum GCOL
   C_ORDER = 0
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   
   C_BAL_FORWARD
   C_REC_QTY
   C_PAY_QTY
   C_REMAIN_QTY
   
   C_PRICE
   C_TOT_PRICE
   C_UNIT_SHORT_NAME
   
   C_OFFICE_MAT_TYPE_CODE
   C_UNIT_CODE
   
   C_OFFICE_MAT_SUM_D_ID
   C_OFFICE_MAT_TYPE_ID
   C_OFFICE_MAT_ID
   C_UNIT_ID
   
   C_BAL_FORWARD_S
   C_REC_QTY_S
   C_PAY_QTY_S

   C_COUNT
End Enum

Private iMode As Enum_ScrMode

Private mcArray As CgrdArray
Private mCGridEx As CGridEX

Private mOfficeMatSumID As String
Private mOrgID As String
Private mBudgetYear As String
Private mPeriod As String

'------------------------------------------ FUNCTION ------------------------------------------

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mcArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดยกมา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับมา", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายไป", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 2, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   
   m_TotalWidth = 27

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mcArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mcArray, , False)
    
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrdData1", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtBudgetYear, i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
   Call SetCtrlProperty(cmdFindBudgetYear, i)
   
   Call SetCtrlProperty(cboPeriod, i)
   
   Call SetSmartTextBoxProperty(txtSummaryDate, i, True, , , Align_Center)
   
   Call SetSmartTextBoxProperty(txtOrgCode, i, True)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(cboReporter, i)
   Call SetSmartTextBoxProperty(txtReporterPos, i, , , gMaxLengthName)
   
   Call SetCtrlProperty(cboAuditor, i)
   Call SetSmartTextBoxProperty(txtAuditorPos, i, , , gMaxLengthName)
   
   Call SetCtrlProperty(cboHeadOff, i)
   Call SetSmartTextBoxProperty(txtHeadOffPos, i, , , gMaxLengthName)
   
   'Just for change bg color --------------------------
   Call SetSmartTextBoxProperty(txtCreateUser, i, True)
   Call SetSmartTextBoxProperty(txtCreateDate, i, True)
   Call SetSmartTextBoxProperty(txtUpdateUser, i, True)
   Call SetSmartTextBoxProperty(txtUpdateDate, i, True)
   '---------------------------------------------------

   Call SetCtrlProperty(cmdSummary, i)
   Call SetCtrlProperty(cmdCancelSummary, i)
   Call SetCtrlProperty(cmdEdit, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdPrint, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   Call SetCtrlProperty(cmdExit, i)

   cmdExit.Top = cmdCancel.Top
   
   cboPeriod.Clear
   cboPeriod.AddItem "12"
   cboPeriod.AddItem "24"
   cboPeriod.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function ValidateSummaryData(Optional ValidateType As enum_ValidateType) As Boolean
On Error GoTo ErrHandle

ValidateSummaryData = False

   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.Visible = True And txtBudgetYear.Enabled = True Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not AccValidate_BudgetYear(txtBudgetYear.Text, , True) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboPeriod.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblPeriod.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboPeriod.Visible = True And cboPeriod.Enabled = True Then
         cboPeriod.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsValidateCboOfficer
   
   Select Case ValidateType
      Case VALIDATE_CONFIRM, VALIDATE_UPDATE
      
         If GetLenght(cboReporter.Text) > 0 And GetLenght(txtReporterPos.Text) > 0 Then
            If GetLenght(cboReporter.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ชื่อ" & lblReporterName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If cboReporter.Visible And cboReporter.Enabled Then
                  cboReporter.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If GetLenght(txtReporterPos.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblReporterName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtReporterPos.Enabled Then
                  txtReporterPos.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If GetLenght(cboAuditor.Text) > 0 And GetLenght(txtAuditorPos.Text) > 0 Then
            If GetLenght(cboAuditor.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ชื่อ" & lblApproverName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If cboAuditor.Visible And cboAuditor.Enabled Then
                  cboAuditor.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If GetLenght(txtAuditorPos.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblApproverName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtAuditorPos.Enabled Then
                  txtAuditorPos.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         If GetLenght(cboHeadOff.Text) > 0 And GetLenght(txtHeadOffPos.Text) > 0 Then
            If GetLenght(cboHeadOff.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ชื่อ" & lblHeaderName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If cboHeadOff.Enabled Then
                  cboHeadOff.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If GetLenght(txtHeadOffPos.Text) = 0 Then
               MsgBox GetMsg(Missing_Data, "ตำแหน่ง" & lblHeaderName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               Me.Enabled = True
               If txtHeadOffPos.Enabled Then
                  txtHeadOffPos.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

         
         
         Set cls = New clsValidateCboOfficer
         
         Call cls.AddCombo(cboReporter)
         Call cls.AddCombo(cboAuditor)
         Call cls.AddCombo(cboHeadOff)
         
         If Not cls.Validate Then
            GoTo BEFORE_EXIT
         End If

   End Select

ValidateSummaryData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSummaryData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSummaryData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean 'บันทึกสรุป
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim lngRetCode As Long
Dim strRetMsg As String

Dim sServiceName As String

Dim iServiceOption As Integer

Dim sBudgetYear As String
Dim sPaymentPeriod As String

Dim sReporterName As String
Dim sReporterPos As String
Dim sAuditorName As String
Dim sAuditorPos As String
Dim sHeadOffName As String
Dim sHeadOffPos As String

Dim ServiceMsg As String

InsertData = False

   sServiceName = "E10_InsSummary"
   
   sBudgetYear = Trim$(txtBudgetYear.Text)
   sPaymentPeriod = Trim$(cboPeriod.Text)
   
   sReporterName = Trim$(cboReporter.Text)
   sReporterPos = Trim$(txtReporterPos.Text)
   
   sAuditorName = Trim$(cboReporter.Text)
   sAuditorPos = Trim$(txtAuditorPos.Text)
   
   sHeadOffName = Trim$(cboHeadOff.Text)
   sHeadOffPos = Trim$(txtHeadOffPos.Text)

   lngSin = gSaSc.SASDAlloc

   '--------------------------------------- LOOP FOR CONFIRM ---------------------------------------
   
   For iServiceOption = 1 To 2
      If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", CStr(iServiceOption)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "PAYMENT_PERIOD", sPaymentPeriod) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, lngSin, "REPORTER_NAME", sReporterName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "REPORTER_POS", sReporterPos) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, lngSin, "AUDITOR_NAME", sAuditorName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "AUDITOR_POS", sAuditorPos) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, lngSin, "HEAD_OFF_NAME", sHeadOffName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "HEAD_OFF_POS", sHeadOffPos) Then GoTo BEFORE_EXIT
     
      If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      
      If iServiceOption = 1 Then
         ServiceMsg = SASDGetValue(gSaSc, lngSout, "SHOW_CONFIRM_DIALOG")
         If ServiceMsg = "Y" Then
            ServiceMsg = SASDGetValue(gSaSc, lngSout, "RET_MSG_TH")
            If MsgBox(ServiceMsg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
               GoTo BEFORE_EXIT
            End If
            GoTo CONTINUE
         Else
            Exit For
         End If
      End If
      
      If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then GoTo BEFORE_EXIT
CONTINUE:
   Next iServiceOption
   
   '--------------------------------------- ---------------- ---------------------------------------

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sReporterName As String
Dim sReporterPos As String
Dim sAuditorName As String
Dim sAuditorPos As String
Dim sHeadOffName As String
Dim sHeadOffPos As String

UpdateData = False

   sServiceName = "E10_UpdSummary"

   sReporterName = Trim$(cboReporter.Text)
   sReporterPos = Trim$(txtReporterPos.Text)
   
   sAuditorName = Trim$(cboAuditor.Text)
   sAuditorPos = Trim$(txtAuditorPos.Text)
   
   sHeadOffName = Trim$(cboHeadOff.Text)
   sHeadOffPos = Trim$(txtHeadOffPos.Text)

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_SUM_ID", mOfficeMatSumID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "REPORTER_NAME", sReporterName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REPORTER_POS", sReporterPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDITOR_NAME", sAuditorName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDITOR_POS", sAuditorPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "HEAD_OFF_NAME", sHeadOffName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "HEAD_OFF_POS", sHeadOffPos) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, lngSout) Then GoTo BEFORE_EXIT

UpdateData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean 'ยกเลิกสรุป
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sServiceName As String

DeleteData = False

   sServiceName = "E10_DelSummary"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_SUM_ID", mOfficeMatSumID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim lngRetCode As Long
Dim sServiceName As String

Dim pMsgDetail As String

Dim i As Integer
Dim RowCount As Long
Dim cls As clsPipeData
Dim pData() As String

Dim sBudgetYear As String
Dim sPaymentPeriod As String

GetData = False

   mcArray.Clear
   mCGridEx.Rebind

   sServiceName = "E10_GetSummary"
   
   sBudgetYear = Trim$(txtBudgetYear.Text)
   sPaymentPeriod = cboPeriod.Text
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PAYMENT_PERIOD", sPaymentPeriod) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
'----------------------------------------- DATA NOT FOUND -----------------------------------------

   lngRetCode = SASDGetValue(gSaSc, lngSout, "RET_CODE")
   If lngRetCode = RET_DATA_NOT_FOUND Then
      pMsgDetail = lblBudgetYear.Caption & " " & txtBudgetYear.Text & " " & lblPeriod.Caption & " " & cboPeriod.List(cboPeriod.listindex) & _
                   vbNewLine & vbNewLine & _
                   "กรุณาจัดทำการสรุปวัสดุประจำงวดก่อน หรือ เปลี่ยน " & lblBudgetYear.Caption & _
                   " หรือ " & lblPeriod.Caption & " ของการสรุปวัสดุประจำงวด"
   Else
      pMsgDetail = ""
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, , , pMsgDetail) Then
   
      iMode = Ready
      Call SetMode_EX(iMode)
      Call SetLocalMode(iMode)
      
      GoTo BEFORE_EXIT
   End If
   
'----------------------------------------- -------------- -----------------------------------------

   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   mOfficeMatSumID = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_SUM_ID")
   mOrgID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   txtOrgCode.Text = SASDGetValue(gSaSc, lngSout, "ORG_CODE") & "-" & SASDGetValue(gSaSc, lngSout, "ORG_SUBCODE")
   txtOrgName.Text = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   cboPeriod.Text = SASDGetValue(gSaSc, lngSout, "PAYMENT_PERIOD")
   
   cboReporter.Text = SASDGetValue(gSaSc, lngSout, "REPORTER_NAME")
   txtReporterPos.Text = SASDGetValue(gSaSc, lngSout, "REPORTER_POS")
   
   cboAuditor.Text = SASDGetValue(gSaSc, lngSout, "AUDITOR_NAME")
   txtAuditorPos.Text = SASDGetValue(gSaSc, lngSout, "AUDITOR_POS")
   
   cboHeadOff.Text = SASDGetValue(gSaSc, lngSout, "HEAD_OFF_NAME")
   txtHeadOffPos.Text = SASDGetValue(gSaSc, lngSout, "HEAD_OFF_POS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   txtSummaryDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"), True)
   
   If RowCount > 0 Then
   
      ReDim pData(GCOL.C_COUNT) As String
      Set cls = New clsPipeData
      
      With cls
      
         Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
         
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
         Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
         Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
         
         Call .SetValue(GCOL.C_BAL_FORWARD, "BAL_FORWARD")
         Call .SetValue(GCOL.C_REC_QTY, "REC_QTY")
         Call .SetValue(GCOL.C_PAY_QTY, "PAY_QTY")
         Call .SetValue(GCOL.C_REMAIN_QTY, "REMAIN_QTY")
         
         Call .SetValue(GCOL.C_PRICE, "PRICE")
         Call .SetValue(GCOL.C_TOT_PRICE, "TOT_PRICE")
         Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
         
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
         Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
         
         Call .SetValue(GCOL.C_OFFICE_MAT_SUM_D_ID, "OFFICE_MAT_SUM_D_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
         Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            
         Call .SetValue(GCOL.C_BAL_FORWARD_S, "BAL_FORWARD_S")
         Call .SetValue(GCOL.C_REC_QTY_S, "REC_QTY_S")
         Call .SetValue(GCOL.C_PAY_QTY_S, "PAY_QTY_S")
   
         For i = 0 To RowCount - 1
         
            pData(GCOL.C_ORDER) = i + 1
         
            pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
            pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
            pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
            
            pData(GCOL.C_BAL_FORWARD) = Format_Number(.GetValue(GCOL.C_BAL_FORWARD), 0)
            pData(GCOL.C_REC_QTY) = Format_Number(.GetValue(GCOL.C_REC_QTY), 0)
            pData(GCOL.C_PAY_QTY) = Format_Number(.GetValue(GCOL.C_PAY_QTY), 0)
            pData(GCOL.C_REMAIN_QTY) = Format_Number(.GetValue(GCOL.C_REMAIN_QTY), 0)
            
            pData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
            pData(GCOL.C_TOT_PRICE) = Format_Number(.GetValue(GCOL.C_TOT_PRICE))
            
            pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
            
            pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
            pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
            
            pData(GCOL.C_OFFICE_MAT_SUM_D_ID) = .GetValue(GCOL.C_OFFICE_MAT_SUM_D_ID)
            pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
            pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
            pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
            
            pData(GCOL.C_BAL_FORWARD_S) = .GetValue(GCOL.C_BAL_FORWARD_S)
            pData(GCOL.C_REC_QTY_S) = .GetValue(GCOL.C_REC_QTY_S)
            pData(GCOL.C_PAY_QTY_S) = .GetValue(GCOL.C_PAY_QTY_S)
   
            mcArray.Add pData
         Next i
   
      End With
      
      mCGridEx.Rebind
      
   End If

GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function OfficeMatSummary() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim lngRetCode As Long
Dim strRetMsg As String

Dim sServiceName As String

Dim iServiceOption As Integer

Dim sBudgetYear As String
Dim sPaymentPeriod As String

Dim ServiceMsg As String

Dim pData() As String
Dim i As Long
Dim RowCount As Long
Dim cls As clsPipeData

OfficeMatSummary = False

   sServiceName = "E10_OfficeMatSummary"
   
   sBudgetYear = Trim$(txtBudgetYear.Text)
   sPaymentPeriod = Trim$(cboPeriod.Text)

   lngSin = gSaSc.SASDAlloc
   
   '--------------------------------------- LOOP FOR CONFIRM ---------------------------------------
   
   For iServiceOption = 1 To 2
      If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", CStr(iServiceOption)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "PAYMENT_PERIOD", sPaymentPeriod) Then GoTo BEFORE_EXIT
      
      If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      
      If iServiceOption = 1 Then
         ServiceMsg = SASDGetValue(gSaSc, lngSout, "SHOW_CONFIRM_DIALOG")
         If ServiceMsg = "Y" Then
            ServiceMsg = SASDGetValue(gSaSc, lngSout, "RET_MSG_TH")
            If MsgBox(ServiceMsg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
               GoTo BEFORE_EXIT
            End If
            GoTo CONTINUE
         End If
      End If
      
      If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
            If lngRetCode = RET_DATA_NOT_FOUND Then
               If SASDGetValue(gSaSc, lngSout, "INSERT_IF_NO_DATA") = "Y" Then
                  OfficeMatSummary = True
                  GoTo BEFORE_EXIT
               Else
               
                  If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, _
                                             "รายละเอียดการรับจ่ายวัสดุสำนักงาน " & _
                                             " ประจำปีงบประมาณ " & txtBudgetYear.Text & _
                                             " งวด " & cboPeriod.Text) Then
                     GoTo BEFORE_EXIT
                  End If
               End If
         End If
         
         GoTo BEFORE_EXIT
      End If
CONTINUE:
   Next iServiceOption
   
   '--------------------------------------- ---------------- ---------------------------------------

   If lngRetCode <> RET_OK And lngRetCode <> RET_DATA_NOT_FOUND Then
      GoTo BEFORE_EXIT
   End If

   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   ReDim pData(GCOL.C_COUNT) As String
   
   If RowCount > 0 Then
   
      Set cls = New clsPipeData
      With cls
      
         Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
         
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
         Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
         Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
         
         Call .SetValue(GCOL.C_BAL_FORWARD, "BAL_FORWARD")
         Call .SetValue(GCOL.C_REC_QTY, "REC_QTY")
         Call .SetValue(GCOL.C_PAY_QTY, "PAY_QTY")
         Call .SetValue(GCOL.C_REMAIN_QTY, "REMAIN_QTY")
         
         Call .SetValue(GCOL.C_PRICE, "PRICE")
         Call .SetValue(GCOL.C_TOT_PRICE, "TOT_PRICE")
         Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
         
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
         Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
         
         Call .SetValue(GCOL.C_OFFICE_MAT_SUM_D_ID, "OFFICE_MAT_SUM_D_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
         Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
         Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            
         Call .SetValue(GCOL.C_BAL_FORWARD_S, "BAL_FORWARD_S")
         Call .SetValue(GCOL.C_REC_QTY_S, "REC_QTY_S")
         Call .SetValue(GCOL.C_PAY_QTY_S, "PAY_QTY_S")
   
         For i = 0 To RowCount - 1
         
            pData(GCOL.C_ORDER) = i + 1
         
            pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
            pData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
            pData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
            
            pData(GCOL.C_BAL_FORWARD) = Format_Number(.GetValue(GCOL.C_BAL_FORWARD), 0)
            pData(GCOL.C_REC_QTY) = Format_Number(.GetValue(GCOL.C_REC_QTY), 0)
            pData(GCOL.C_PAY_QTY) = Format_Number(.GetValue(GCOL.C_PAY_QTY), 0)
            pData(GCOL.C_REMAIN_QTY) = Format_Number(.GetValue(GCOL.C_REMAIN_QTY), 0)
            
            pData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
            pData(GCOL.C_TOT_PRICE) = Format_Number(.GetValue(GCOL.C_TOT_PRICE))
            
            pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
            
            pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
            pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
            
            pData(GCOL.C_OFFICE_MAT_SUM_D_ID) = .GetValue(GCOL.C_OFFICE_MAT_SUM_D_ID)
            pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
            pData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
            pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
            
            pData(GCOL.C_BAL_FORWARD_S) = .GetValue(GCOL.C_BAL_FORWARD_S)
            pData(GCOL.C_REC_QTY_S) = .GetValue(GCOL.C_REC_QTY_S)
            pData(GCOL.C_PAY_QTY_S) = .GetValue(GCOL.C_PAY_QTY_S)
   
            mcArray.Add pData
         Next i
      End With
      
   End If
   
   mCGridEx.Rebind
   
OfficeMatSummary = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "OfficeMatSummary")
   Err.Raise gErrhandler.LastErrNo, "OfficeMatSummary", gErrhandler.LastErrMsg
End Function

Private Sub SetMode_EX(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         cmdSummary.Visible = False: cmdSummary.Enabled = False
         cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
         cmdEdit.Visible = False: cmdEdit.Enabled = False
         cmdPrint.Visible = False: cmdPrint.Enabled = False
         
         cmdSearch.Visible = True: cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         
         cmdSave.Visible = False: cmdSave.Enabled = False
         cmdCancel.Visible = False: cmdCancel.Enabled = False
         
         cmdExit.Visible = True: cmdExit.Enabled = True
         
      Case Ready
         cmdSave.Visible = False: cmdSave.Enabled = False
         cmdCancel.Visible = False: cmdCancel.Enabled = False
         cmdExit.Visible = True: cmdExit.Enabled = True
         
         If Not mOfficeMatSumID = "" Then
            cmdEdit.Visible = True: cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdSummary.Visible = False: cmdSummary.Enabled = False
            cmdCancelSummary.Visible = True: cmdCancelSummary.Enabled = cBoolTag(cmdCancelSummary.tag)
            cmdPrint.Visible = True: cmdPrint.Enabled = cBoolTag(cmdPrint.tag)

            cmdSearch.Visible = True: cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         Else
            
            cmdEdit.Visible = False: cmdEdit.Enabled = False
            cmdPrint.Visible = False: cmdPrint.Enabled = False
         
            cmdSummary.Visible = True: cmdSummary.Enabled = cBoolTag(cmdSummary.tag)
            cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
            
            cmdSearch.Visible = False: cmdSearch.Enabled = False

         End If

      Case Add
      Case Edit
         cmdSummary.Visible = False: cmdSummary.Enabled = False
         cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
         cmdEdit.Visible = True: cmdEdit.Enabled = False
         cmdSearch.Visible = False: cmdSearch.Enabled = False
         
         cmdPrint.Visible = False: cmdPrint.Enabled = False

         cmdSave.Visible = True: cmdSave.Enabled = True
         cmdCancel.Visible = True: cmdCancel.Enabled = True
         
         cmdExit.Visible = False: cmdExit.Enabled = False
         
      Case Accept
         cmdSummary.Visible = True: cmdSummary.Enabled = False
         cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
         cmdEdit.Visible = False: cmdEdit.Enabled = False
         cmdSearch.Visible = False: cmdSearch.Enabled = False
         
         cmdPrint.Visible = False: cmdPrint.Enabled = False

         cmdSave.Visible = True: cmdSave.Enabled = True
         cmdCancel.Visible = True: cmdCancel.Enabled = True
         
         cmdExit.Visible = False: cmdExit.Enabled = False
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode_EX")
   Err.Raise gErrhandler.LastErrNo, "SetMode_EX", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         txtBudgetYear.Enabled = True
         cmdFindBudgetYear.Enabled = cBoolTag(cmdSearch.tag)
         cboPeriod.Enabled = True
         
         grdData.Enabled = False
         
         cboReporter.Enabled = False
         txtReporterPos.Enabled = False
         
         cboAuditor.Enabled = False
         txtAuditorPos.Enabled = False
         
         cboHeadOff.Enabled = False
         txtHeadOffPos.Enabled = False
         
'         cmdSummary.Visible = False: cmdSummary.Enabled = False
'         cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
         
      Case Ready
         txtBudgetYear.Enabled = True
         cmdFindBudgetYear.Enabled = cBoolTag(cmdSearch.tag)
         cboPeriod.Enabled = True
         
         grdData.Enabled = True
         
         cboReporter.Enabled = False
         txtReporterPos.Enabled = False
         
         cboAuditor.Enabled = False
         txtAuditorPos.Enabled = False
         
         cboHeadOff.Enabled = False
         txtHeadOffPos.Enabled = False
         
'         If Not mOfficeMatSumID = "" Then
'            cmdSummary.Visible = False: cmdSummary.Enabled = False
'            cmdCancelSummary.Visible = True: cmdCancelSummary.Enabled = cBoolTag(cmdCancelSummary.tag)
'         Else
'            cmdEdit.Visible = False: cmdEdit.Enabled = False
'            cmdPrint.Visible = False: cmdPrint.Enabled = False
'
'            cmdSummary.Visible = True: cmdSummary.Enabled = cBoolTag(cmdSummary.tag)
'            cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
'         End If
         
         mLock.UnlockUI
         If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
            txtBudgetYear.SetFocus
         End If
         
      Case Add
         txtBudgetYear.Enabled = True
         cmdFindBudgetYear.Enabled = True
         cboPeriod.Enabled = True
         
         grdData.Enabled = True
         
         cboReporter.Enabled = False
         txtReporterPos.Enabled = False
         
         cboAuditor.Enabled = False
         txtAuditorPos.Enabled = False
         
         cboHeadOff.Enabled = False
         txtHeadOffPos.Enabled = False
         
         cmdSummary.Visible = True: cmdSummary.Enabled = cBoolTag(cmdSummary.tag)
         cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
         
         mLock.UnlockUI
         If cmdSummary.Visible And cmdSummary.Enabled Then
            cmdSummary.SetFocus
         End If
      
      Case Edit
         txtBudgetYear.Enabled = False
         cmdFindBudgetYear.Enabled = False
         cboPeriod.Enabled = False
         
         grdData.Enabled = True
         
         cboReporter.Enabled = True
         txtReporterPos.Enabled = True
         
         cboAuditor.Enabled = True
         txtAuditorPos.Enabled = True
         
         cboHeadOff.Enabled = True
         txtHeadOffPos.Enabled = True
         
         cmdSummary.Visible = False: cmdSummary.Enabled = False
         cmdCancelSummary.Visible = True: cmdCancelSummary.Enabled = False
         
         mLock.UnlockUI
         If cboReporter.Visible And cboReporter.Enabled Then
            cboReporter.SetFocus
         End If
         
      Case Accept
         txtBudgetYear.Enabled = False
         cmdFindBudgetYear.Enabled = False
         cboPeriod.Enabled = False
         
         grdData.Enabled = True
      
         cboReporter.Enabled = True
         txtReporterPos.Enabled = True
         
         cboAuditor.Enabled = True
         txtAuditorPos.Enabled = True
         
         cboHeadOff.Enabled = True
         txtHeadOffPos.Enabled = True
         
         cmdSearch.Visible = False: cmdSearch.Enabled = False
         
         cmdSave.Visible = True: cmdSave.Enabled = True
         cmdCancel.Visible = True: cmdCancel.Enabled = True
         cmdExit.Visible = False: cmdExit.Enabled = False
         
         cmdSummary.Visible = True: cmdSummary.Enabled = False
         cmdCancelSummary.Visible = False: cmdCancelSummary.Enabled = False
         
         mLock.UnlockUI
         If cmdSave.Visible And cmdSave.Enabled Then
            cmdSave.SetFocus
         End If

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mcArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mcArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(ClearByChangeBudgetYear As Boolean)
On Error GoTo ErrHandle

   mOfficeMatSumID = ""

   If Not ClearByChangeBudgetYear Then
      txtBudgetYear.Text = ""
      cboPeriod.listindex = -1
   End If
   
   txtSummaryDate.Text = ""

   ClearGrid
   
   cboReporter.Text = ""
   cboAuditor.Text = ""
   cboHeadOff.Text = ""
   
   txtReporterPos.Text = ""
   txtAuditorPos.Text = ""
   txtHeadOffPos.Text = ""
   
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

Private Sub DoExit()
On Error GoTo ErrHandle

   RaiseEvent UnloadForm
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub DoSearchJob()
On Error GoTo ErrHandle
Dim frm As frmEMSSA48
Set frm = New frmEMSSA48

   Load frm
   frm.Show vbModal
   
   If frm.P_SELECTED Then

      txtBudgetYear.Text = frm.P_BUDGET_YEAR
      cboPeriod.Text = frm.P_PAYMENT_PERIOD
   
      If Not GetData Then GoTo BEFORE_EXIT
      
      iMode = Ready
      Call SetMode_EX(iMode)
      Call SetLocalMode(iMode)
      
   End If
   
   Unload frm
   Set frm = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoSearchJob")
   Err.Raise gErrhandler.LastErrNo, "DoSearchJob", gErrhandler.LastErrMsg
End Sub

Private Sub OnGetData()
On Error GoTo ErrHandle

   iMode = Initial
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

   If Not ValidateSummaryData Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGetData")
   Err.Raise gErrhandler.LastErrNo, "OnGetData", gErrhandler.LastErrMsg
End Sub

'--------------------------------------- COMBO SELECT ---------------------------------------

Private Sub cboReporter_Click()
   txtReporterPos.Text = cboReporter.Text2
End Sub

Private Sub cboReporter_Change()
   txtReporterPos.Text = cboReporter.Text2
End Sub

Private Sub cboAuditor_Click()
   txtAuditorPos.Text = cboAuditor.Text2
End Sub

Private Sub cboAuditor_Change()
   txtAuditorPos.Text = cboAuditor.Text2
End Sub

Private Sub cboHeadOff_Click()
   txtHeadOffPos.Text = cboHeadOff.Text2
End Sub

Private Sub cboHeadOff_Change()
   txtHeadOffPos.Text = cboHeadOff.Text2
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim mReport As clsRptEMSRA08
   Set mReport = New clsRptEMSRA08
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP

   mReport.P_ORG_ID = gUser.Org_ID
   mReport.P_REPORT_ORG_ID = gUser.Org_ID
   mReport.P_BUDGET_YEAR = txtBudgetYear.Text
   mReport.P_PAYMENT_PERIOD = cboPeriod.Text
   mReport.P_ORG_NAME = txtOrgName.Text
         
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   End If
   
   Set mVSP = Nothing
   Set mReport = Nothing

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

'--------------------------------------- TRANSACTION BUTTON -------------------------------------

Private Sub cmdSummary_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateSummaryData Then GoTo BEFORE_EXIT
   If Not OfficeMatSummary Then GoTo BEFORE_EXIT

   iMode = Accept
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSummary_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSummary_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการยกเลิกการสรุปวัสดุประจำงวด หรือไม่", _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateSummaryData Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(False)
   
   iMode = Initial
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSummary_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = Edit
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Accept Then
      If Not ValidateSummaryData(VALIDATE_CONFIRM) Then GoTo BEFORE_EXIT
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not ValidateSummaryData(VALIDATE_UPDATE) Then GoTo BEFORE_EXIT
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Accept Then
      iMode = Initial
      Call ClearScreen(False)
   ElseIf iMode = Edit Then
      If Not GetData Then
         mOfficeMatSumID = ""
         ClearScreen (True) 'Seem clear by ChangeBudgetYear
      End If
      iMode = Ready
   End If

   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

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

'--------------------------------------- EVENT -------------------------------------

Private Sub cboPeriod_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearScreen True
   OnGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPeriod_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboPeriod_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearScreen True
   OnGetData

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   DoSearchJob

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

Private Sub cmdFindBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   DoSearchJob

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mcArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Me.tag = SCREEN_ID
   
   cmdSummary.tag = "SUMMARY"
   cmdCancelSummary.tag = "CANCEL_SUMMARY"
   cmdEdit.tag = "EDIT"
   
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   cboReporter.Clone = gCboOfficer
   cboReporter.LockLevel = cbsOffice
   
   cboAuditor.Clone = gCboOfficer
   cboAuditor.LockLevel = cbsOffice
   
   cboHeadOff.Clone = gCboOfficer
   cboHeadOff.LockLevel = cbsOffice
   
   iMode = Initial
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)
   
   SendKeys "{TAB}"
   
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

   Set mcArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Set frmEMSSA17 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call ClearScreen(True)
   
   iMode = Initial
   Call SetMode_EX(iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If Trim$(txtBudgetYear.Text) = "" Then GoTo BEFORE_EXIT
   
   OnGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
