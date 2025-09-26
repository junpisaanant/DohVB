VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS513 
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTmpSearch 
      Caption         =   "..."
      Height          =   375
      Left            =   6240
      TabIndex        =   43
      Top             =   6660
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdAccountClose 
      Caption         =   "ปิดบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6680
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   11700
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1650
         TabIndex        =   0
         Top             =   240
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Height          =   2750
         Left            =   240
         TabIndex        =   23
         Top             =   3290
         Width           =   11295
         Begin VB.ComboBox cboCloseMonth 
            Enabled         =   0   'False
            Height          =   315
            Left            =   1470
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   720
            Width           =   1485
         End
         Begin EMS.ComboSelect cboRecordName 
            Height          =   315
            Left            =   1455
            TabIndex        =   4
            Top             =   1080
            Width           =   4500
            _ExtentX        =   7938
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
         Begin EMS.SmartTextBox txtAuditRemark 
            Height          =   630
            Left            =   7395
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   1440
            Width           =   3780
            _ExtentX        =   6668
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   630
            Left            =   1455
            TabIndex        =   6
            Top             =   1800
            Width           =   4500
            _ExtentX        =   7938
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtAuditUser 
            Height          =   315
            Left            =   7400
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   720
            Width           =   3780
            _ExtentX        =   6668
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
         Begin EMS.SmartTextBox txtAuditDate 
            Height          =   315
            Left            =   7400
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   360
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtRecordPos 
            Height          =   315
            Left            =   1455
            TabIndex        =   5
            Top             =   1440
            Width           =   4500
            _ExtentX        =   7938
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtCloseDate 
            Height          =   315
            Left            =   4845
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   720
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtCLoseYear 
            Height          =   315
            Left            =   2985
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   720
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtAuditStatus 
            Height          =   315
            Left            =   7400
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   1080
            Width           =   2000
            _ExtentX        =   3519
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
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   375
            Left            =   9360
            TabIndex        =   7
            Top             =   2150
            Width           =   1815
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2190
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   360
            Width           =   3750
            _ExtentX        =   6615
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
         Begin EMS.SmartTextBox txtOrgCode 
            Height          =   315
            Left            =   1450
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   360
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label lblRecordPos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้ปิดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   115
            TabIndex        =   42
            Top             =   1485
            Width           =   1260
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   6615
            TabIndex        =   40
            Top             =   1485
            Width           =   675
         End
         Begin VB.Label lblAuditUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้ตรวจสอบ"
            Height          =   195
            Left            =   6315
            TabIndex        =   36
            Top             =   765
            Width           =   960
         End
         Begin VB.Label lblCheckDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ตรวจสอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6300
            TabIndex        =   34
            Top             =   360
            Width           =   975
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   6810
            TabIndex        =   31
            Top             =   1100
            Width           =   465
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   685
            TabIndex        =   30
            Top             =   420
            Width           =   690
         End
         Begin VB.Label lblMonth 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เดือน/ปี ที่ปิดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   100
            TabIndex        =   27
            Top             =   780
            Width           =   1275
         End
         Begin VB.Label lblCloseDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปิดบัญชี"
            Height          =   195
            Left            =   3890
            TabIndex        =   26
            Top             =   780
            Width           =   870
         End
         Begin VB.Label lblRecordName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้ปิดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   520
            TabIndex        =   25
            Top             =   1100
            Width           =   855
         End
         Begin VB.Label lblRemark 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียด"
            Height          =   195
            Left            =   565
            TabIndex        =   24
            Top             =   1845
            Width           =   810
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   14
         Top             =   6050
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   18
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   17
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   16
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   15
            Top             =   120
            Width           =   435
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2600
         Left            =   240
         TabIndex        =   11
         Top             =   670
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   4577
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
         FormatStyle(1)  =   "frmACCS513.frx":0000
         FormatStyle(2)  =   "frmACCS513.frx":015C
         FormatStyle(3)  =   "frmACCS513.frx":020C
         FormatStyle(4)  =   "frmACCS513.frx":02C0
         FormatStyle(5)  =   "frmACCS513.frx":0398
         FormatStyle(6)  =   "frmACCS513.frx":0450
         FormatStyle(7)  =   "frmACCS513.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS513.frx":0550
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   690
         TabIndex        =   38
         Top             =   315
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdAdjAccount 
      Caption         =   "ยืนยันปรับปรุงการปิดบัญชี / ส่งส่วนกลาง"
      Height          =   375
      Left            =   1410
      TabIndex        =   2
      Top             =   6680
      Width           =   3165
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10365
      TabIndex        =   9
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10365
      TabIndex        =   10
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "ยืนยันการปิดบัญชี / ส่งส่วนกลาง"
      Height          =   375
      Left            =   7140
      TabIndex        =   8
      Top             =   6680
      Width           =   3165
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ชื่อผู้ปิดบัญชี"
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   0
      TabIndex        =   39
      Top             =   0
      Width           =   855
   End
End
Attribute VB_Name = "frmACCS513"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "การบันทึกปิดบัญชีสิ้นเดือน"
Private Const MODULE_NAME = "frmACCS513"
Private Const SCREEN_ID = "ACCS513"
Private iMode  As Enum_ScrMode
Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private bFromLoad As Boolean

Private Const CMD_SAVE_NAME_BRANCH As String = "ยืนยันการปิดบัญชี / ส่งส่วนกลาง"
Private Const CMD_SAVE_NAME_CENTER As String = "ยืนยันการปิดบัญชี"
Private Const CMD_EDIT_NAME_BRANCH As String = "ยืนยันปรับปรุงการปิดบัญชี / ส่งส่วนกลาง"
Private Const CMD_EDIT_NAME_CENTER As String = "ยืนยันปรับปรุงการปิดบัญชี"

Private mFromWarningPage As Boolean
Private mBudgetYear As String

Private Enum COL
   MONTH_YEAR = 0
   CLOSE_DATE
   STATUS_NAME
   RECORDER_NAME
   EXAMINE_DATE
   EXAMINER_NAME
   EXAMINER_REMARK
   '
   EXAMINE_STATUS
   TB_MM_ID
   ORG_ID
   TB_MM_MONTH
   TB_MM_YYYY
   EXAMINER_POS
   RECORDER_POS
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   Remark
   ORG_CODE
   ORG_NAME
   count
End Enum
Private mStatus As String
Private mExamineStatus As String
Private mTbMMMonth As String
Private mTbMMYear As String
Private bFromM501 As Boolean


Public Property Let P_FROM_WARNING_PAGE(pValue As Boolean)
   mFromWarningPage = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let pFrom501(val As Boolean)
   bFromM501 = val
End Property


Private Sub DoExit()
On Error GoTo ErrHandle

   If mFromWarningPage Then
      frmACCS531.P_FROM_MAIN_MENU = bFromM501
      frmACCS531.ReloadData
   End If

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional errCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim cls As clsPipeData
Dim i As Long
Dim pData() As String
LoadData = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, "A5_LstTrialBalanceMM", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   errCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If errCode <> RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("ไม่พบข้อมูลการปิดบัญชีสิ้นเดือนของปีงบประมาณ " & txtBudgetYear.Text, vbInformation, MSG_TITLE_INFORMATION)
      LoadData = True
     
      
      GoTo BEFORE_EXIT
   End If
   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.TB_MM_ID, "TB_MM_ID")
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.TB_MM_MONTH, "TB_MM_MONTH")
   Call cls.SetValue(COL.TB_MM_YYYY, "TB_MM_YYYY")
   Call cls.SetValue(COL.CLOSE_DATE, "CLOSE_DATE")
   Call cls.SetValue(COL.EXAMINE_STATUS, "EXAMINE_STATUS")
   Call cls.SetValue(COL.EXAMINE_DATE, "EXAMINE_DATE")
   Call cls.SetValue(COL.EXAMINER_NAME, "EXAMINER_NAME")
   Call cls.SetValue(COL.EXAMINER_POS, "EXAMINER_POS")
   Call cls.SetValue(COL.EXAMINER_REMARK, "EXAMINER_REMARK")
   Call cls.SetValue(COL.RECORDER_NAME, "RECORDER_NAME")
   Call cls.SetValue(COL.RECORDER_POS, "RECORDER_POS")
   Call cls.SetValue(COL.Remark, "REMARK")
   Call cls.SetValue(COL.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.UPDATE_DATETIME, "UPDATE_DATETIME")
   
   Call cls.SetValue(COL.ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.ORG_CODE, "ORG_FULLCODE")
   
   
   For i = 0 To rowCount - 1
      ReDim pData(COL.count) As String
      
      
      pData(COL.TB_MM_ID) = cls.GetValue(COL.TB_MM_ID)
      
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.TB_MM_MONTH) = cls.GetValue(COL.TB_MM_MONTH)
      pData(COL.TB_MM_YYYY) = cls.GetValue(COL.TB_MM_YYYY)
      pData(COL.CLOSE_DATE) = ThaiDate(cls.GetValue(COL.CLOSE_DATE))
      pData(COL.EXAMINE_STATUS) = cls.GetValue(COL.EXAMINE_STATUS)
      pData(COL.EXAMINE_DATE) = ThaiDate(cls.GetValue(COL.EXAMINE_DATE))
      pData(COL.EXAMINER_NAME) = cls.GetValue(COL.EXAMINER_NAME)
      pData(COL.EXAMINER_POS) = cls.GetValue(COL.EXAMINER_POS)
      pData(COL.EXAMINER_REMARK) = cls.GetValue(COL.EXAMINER_REMARK)
      pData(COL.RECORDER_NAME) = cls.GetValue(COL.RECORDER_NAME)
      pData(COL.RECORDER_POS) = cls.GetValue(COL.RECORDER_POS)
      pData(COL.CREATE_USER) = cls.GetValue(COL.CREATE_USER)
      pData(COL.CREATE_DATETIME) = cls.GetValue(COL.CREATE_DATETIME)
      pData(COL.UPDATE_USER) = cls.GetValue(COL.UPDATE_USER)
      pData(COL.UPDATE_DATETIME) = cls.GetValue(COL.UPDATE_DATETIME)
      pData(COL.CLOSE_DATE) = ThaiDate(Mid(pData(COL.UPDATE_DATETIME), 1, 10))
      pData(COL.MONTH_YEAR) = ShortMonthTH(val(pData(COL.TB_MM_MONTH))) & " " & Mid(pData(COL.TB_MM_YYYY), 3)
      pData(COL.ORG_NAME) = cls.GetValue(COL.ORG_NAME)
      pData(COL.ORG_CODE) = cls.GetValue(COL.ORG_CODE)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
      Select Case pData(COL.EXAMINE_STATUS)
         Case EXAMINE_STATUS_R: pData(COL.STATUS_NAME) = EXAMINE_STATUS_R_DESC
         Case EXAMINE_STATUS_W: pData(COL.STATUS_NAME) = EXAMINE_STATUS_W_DESC
         Case EXAMINE_STATUS_S: pData(COL.STATUS_NAME) = EXAMINE_STATUS_S_DESC
      End Select
      mCArray.Add pData
   Next i

  LoadData = True
BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition
Set mCGridEX = New CGridEX

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน / ปี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ปิดบัญชี", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสอบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ตรวจสอบ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXAMINE_STATUS", 3, jgexAlignLeft, , , False)
   
   m_TotalWidth = 21
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   
   grdData.Columns(1).Width = 1200
   grdData.Columns(2).Width = 1275
   grdData.Columns(3).Width = 1530
   grdData.Columns(4).Width = 1755
   grdData.Columns(5).Width = 1290
   grdData.Columns(6).Width = 1935
   grdData.Columns(7).Width = 2880
   
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   Set fmtCon = grdData.FmtConditions.Add(COL.EXAMINE_STATUS + 1, jgexEqual, "R")
   fmtCon.FormatStyle.ForeColor = &HFF&
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub OnCboCloseMonthChange()
On Error GoTo ErrHandle

   If cboCloseMonth.ListCount <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If cboCloseMonth.listindex > 2 Then
      txtCLoseYear.Text = txtBudgetYear.Text
   Else
      txtCLoseYear.Text = val(txtBudgetYear.Text) - 1
   End If
   
   If cboCloseMonth.listindex < 0 Then
      cmdDetail.Enabled = False
   Else
      cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboCloseMonthChange")
   Err.Raise gErrhandler.LastErrNo, "OnCboCloseMonthChange", gErrhandler.LastErrMsg
End Sub

Private Sub cboCloseMonth_Change()
On Error GoTo ErrHandle

   Call OnCboCloseMonthChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCloseMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCloseMonth_Click()
On Error GoTo ErrHandle
   
   Call OnCboCloseMonthChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCloseMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecordName_Change()
On Error GoTo ErrHandle
   txtRecordPos.Text = cboRecordName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecordName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecordName_Click()
On Error GoTo ErrHandle

   txtRecordPos.Text = cboRecordName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecordName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccountClose_Click()
On Error GoTo ErrHandle
   
   
   Call SetButton(Add)
   Call ClearData(False, False)
   Call A5_GetTrialBalanceMM
   
   
   txtOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   txtOrgCode.tag = gUser.ORG_ID
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccountClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdjAccount_Click()
On Error GoTo ErrHandle

   txtCloseDate.Text = ThaiDate(gCurrentDate)
   Call SetButton(edit)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdjAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearData(, False)
   Call SetButton(Ready)
   
   If mCArray.ItemCount > 0 Then
      If val(mCArray(mCArray.ItemCount, COL.TB_MM_MONTH)) = 9 Then
         cmdAccountClose.Visible = False
      End If
   End If

   Call FocusGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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
   
   
   If cboCloseMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือน/ปี ที่ปิดบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboCloseMonth.Enabled Then cboCloseMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If cboRecordName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRecordName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboRecordName.Enabled Then cboRecordName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtRecordPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRecordPos.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRecordPos.Enabled Then txtRecordPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtRemark.Text) > 250 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRemark.Caption, "[ความยาวไม่เกิน 250 ตัวอักษร]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRecordPos.Enabled Then txtRecordPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboRecordName)
   If Not cls.Validate Then
      mLock.UnlockUI: If cboRecordName.Enabled Then cboRecordName.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not InsertData Then GoTo BEFORE_EXIT
   Call GetData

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAccountClose.tag = "ADD"
   cmdAdjAccount.tag = "ADJUST"
   cmdDetail.tag = "DETAIL"
   cmdTmpSearch.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetButton(Initial)
   Call LoadComboBudgetMonth(cboCloseMonth)
   
   bFromLoad = True
   
   cboRecordName.Clone = gCboOfficer
   cboRecordName.LockLevel = cbsOffice
   
   If mFromWarningPage Then
      txtBudgetYear.Text = mBudgetYear
      Call GetData
   Else
       txtBudgetYear.Text = gUser.Default_Budget_Year
      
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
                  txtBudgetYear.SetFocus
      End If
   End If
   
   If gUser.IsOrgCenter Then
      cmdAdjAccount.Caption = CMD_EDIT_NAME_CENTER
      cmdSave.Caption = CMD_SAVE_NAME_CENTER
   Else
      cmdAdjAccount.Caption = CMD_EDIT_NAME_BRANCH
      cmdSave.Caption = CMD_SAVE_NAME_BRANCH
   End If
   
  
   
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

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   Dim sMonth As String
   Dim sYear As String
   Dim sBudgetYear As String
   Dim row As Long
   Dim bAdjAccount As Boolean
   Dim frm As frmACCS513_1
   Set frm = New frmACCS513_1
   
   row = grdData.row
   If Not ValidateDetailClick Then GoTo BEFORE_EXIT
   Call GetIndexOfCboBudgetMonth(cboCloseMonth, sMonth)
   sBudgetYear = txtBudgetYear.Text
   sYear = txtCLoseYear.Text
   If mCArray(row, COL.EXAMINE_STATUS) = EXAMINE_STATUS_R Then
      bAdjAccount = True
   Else
      bAdjAccount = False
   End If
      
   If row > 0 And iMode = Ready Then
      sMonth = mCArray(row, COL.TB_MM_MONTH)
      sYear = mCArray(row, COL.TB_MM_YYYY)
   End If
   frm.BUDGET_YEAR = sBudgetYear
   frm.MM_MONTH = sMonth
   frm.MM_YEAR = sYear
   frm.pAdjAccount = bAdjAccount
   
   Load frm
   
   Call Openform_Child(frm, frmMain.hwnd, True)
   
BEFORE_EXIT:

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateDetailClick() As Boolean
On Error GoTo ErrHandle
ValidateDetailClick = False
   If mTbMMMonth = "" And cboCloseMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือน/ปี ที่ปิดบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboCloseMonth.Enabled Then cboCloseMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
ValidateDetailClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailClick")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailClick", gErrhandler.LastErrMsg
End Function


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

'   If mFromWarningPage Then
'      If Not frmACCS531.ReloadData Then
'         GoTo BEFORE_EXIT
'      End If
'   End If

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
Private Sub EnabledDetail(val As Boolean)
On Error GoTo ErrHandle
   cboRecordName.Locked = Not val
   txtRecordPos.Locked = Not val
   txtRemark.Locked = Not val
   grdData.Enabled = val
   txtBudgetYear.Locked = val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledDetail")
   Err.Raise gErrhandler.LastErrNo, "EnabledDetail", gErrhandler.LastErrMsg
End Sub
Private Sub SetButton(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   iMode = mode
   cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
   cmdDetail.Visible = True
   cmdAccountClose.Enabled = False
   cmdAccountClose.Visible = False
   cmdAdjAccount.Enabled = False
   cmdAdjAccount.Visible = False
   cboCloseMonth.Enabled = False
   Select Case mode
      Case Initial
         Call EnabledDetail(False)
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         cmdDetail.Visible = False
         
      Case Add, edit
         Call EnabledDetail(True)
         grdData.Enabled = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         If mode = edit Then
            cmdAdjAccount.Visible = True
         Else
            cmdAccountClose.Visible = True
            If cboCloseMonth.listindex > 0 Then
               cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
            Else
               cmdDetail.Enabled = False
            End If
         End If
      Case Ready
         Call EnabledDetail(False)
         grdData.Enabled = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         cmdAccountClose.Enabled = cBoolTag(cmdAccountClose.tag)
         cmdAccountClose.Visible = True
         cmdAdjAccount.Enabled = cBoolTag(cmdAdjAccount.tag)
         cmdAdjAccount.Visible = True
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call FocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call ClearData
   Call SetButton(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub ClearData(Optional bClearYear As Boolean = False, Optional bClearGrid As Boolean = True)
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In Me
      If ctrl.name = txtBudgetYear.name Then
         If bClearYear Then Call ClearControlData(ctrl)
      Else
         Call ClearControlData(ctrl)
      End If
   Next ctrl
   
   If mCArray.ItemCount > 0 And bClearGrid Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub
Private Sub FocusGrid()
On Error GoTo ErrHandle
   Dim row As Long
   row = grdData.row
   cmdDetail.Enabled = False
   cmdAdjAccount.Visible = False
   If row < 1 Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   txtOrgCode.Text = Format_Org(mCArray(row, COL.ORG_CODE))
   txtOrgName.Text = mCArray(row, COL.ORG_NAME)
   cboCloseMonth.Text = LongMonthTH(val(mCArray(row, COL.TB_MM_MONTH)))
   txtCLoseYear.Text = mCArray(row, COL.TB_MM_YYYY)
   txtCloseDate.Text = mCArray(row, COL.CLOSE_DATE)
   cboRecordName.Text = mCArray(row, COL.RECORDER_NAME)
   txtRecordPos.Text = mCArray(row, COL.RECORDER_POS)
   txtRemark.Text = mCArray(row, COL.Remark)
   txtAuditDate.Text = mCArray(row, COL.EXAMINE_DATE)
   txtAuditUser.Text = mCArray(row, COL.EXAMINER_NAME)
   txtAuditStatus.Text = mCArray(row, COL.STATUS_NAME)
   txtAuditRemark.Text = mCArray(row, COL.EXAMINER_REMARK)
   
   txtCreateDate.Text = ThaiDate(mCArray(row, COL.CREATE_DATETIME))
   txtUpdateDate.Text = ThaiDate(mCArray(row, COL.UPDATE_DATETIME))
   txtCreateUser.Text = mCArray(row, COL.CREATE_USER)
   txtUpdateUser.Text = mCArray(row, COL.UPDATE_USER)
   
   If mCArray(row, COL.EXAMINE_STATUS) = EXAMINE_STATUS_R Then
      cmdAdjAccount.Visible = True
      cmdAdjAccount.Enabled = cBoolTag(cmdAdjAccount.tag)
   Else
      cmdAdjAccount.Visible = False
   End If
   
   cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub GetData()
On Error GoTo ErrHandle
Dim row As Long
   
   row = grdData.row
   
   If Not AccValidate_BudgetYear(txtBudgetYear.Text, , True) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   If Not LoadData Then GoTo BEFORE_EXIT

   If iMode = Add Then row = mCArray.ItemCount
   Call SetButton(Ready)
   grdData.row = row
   Call FocusGrid
   
   If mCArray.ItemCount > 0 Then
      If val(mCArray(mCArray.ItemCount, COL.TB_MM_MONTH)) = 9 Then
         cmdAccountClose.Visible = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   
   
   Call GetData
   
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

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String

InsertData = False

   pSASD = gSaSc.SASDAlloc
    
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A5_InsTrialBalanceMM", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      Call GetResMsg(0, GetMsg(COMPLETE, cmdAccountClose.Caption), , vbInformation, MSG_TITLE_INFORMATION)
   Else
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
      Call GetResMsg(0, GetMsg(COMPLETE, cmdAdjAccount.Caption), , vbInformation, MSG_TITLE_INFORMATION)
   End If

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sTbMMId As String
   Dim sStatus As String
   Dim row As String
   
   AddVar = False
   
   row = grdData.row
   
   sTbMMId = ""
   
   Call GetIndexOfCboBudgetMonth(cboCloseMonth, mTbMMMonth)
   If iMode = edit Then
      If row <= 0 Then GoTo BEFORE_EXIT
      sTbMMId = mCArray(row, COL.TB_MM_ID)
      mTbMMMonth = mCArray(row, COL.TB_MM_MONTH)
      mTbMMYear = mCArray(row, COL.TB_MM_YYYY)
      mExamineStatus = mCArray(row, COL.EXAMINE_STATUS)
      mStatus = "N"
   End If
   

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", IIf(iMode = Add, "1", "2")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_ID", sTbMMId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_MONTH", mTbMMMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TB_MM_YYYY", Trim(txtCLoseYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", mStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINE_STATUS", mExamineStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", cboRecordName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", txtRecordPos.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   
 AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function
Private Function A5_GetTrialBalanceMM() As Boolean
On Error GoTo ErrHandle
Dim tmp As String
Dim pSASD As Long
Dim rcode As Long
Dim errCode As Long

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_GetTrialBalanceMM", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_List(gSaSc, rcode, errCode) Then GoTo BEFORE_EXIT
   
   txtCloseDate.Text = ThaiDate(gCurrentDate)
   If errCode = RET_DATA_NOT_FOUND Then
      cboCloseMonth.Enabled = True
      mLock.UnlockUI
      cboCloseMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   tmp = gSaSc.SASDGetValue(rcode, "YYYYMM")
   cboRecordName.Text = gSaSc.SASDGetValue(rcode, "RECORDER_NAME")
   txtRecordPos.Text = gSaSc.SASDGetValue(rcode, "RECORDER_POS")
   mTbMMYear = Mid$(tmp, 1, 4)
   mTbMMMonth = Right$(tmp, 2)
   txtOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   txtCLoseYear.Text = mTbMMYear
   cboCloseMonth.Text = LongMonthTH(val(mTbMMMonth))
   'txtCLoseMonthYear.Text = LongMonthTH(val(mTbMMMonth)) & " " &
   

   mLock.UnlockUI
   cboRecordName.SetFocus

BEFORE_EXIT:
   mStatus = "N"
   mExamineStatus = "W"
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A5_GetTrialBalanceMM")
   Err.Raise gErrhandler.LastErrNo, "A5_GetTrialBalanceMM", gErrhandler.LastErrMsg
End Function

