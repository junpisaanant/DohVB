VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS235 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8385
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8385
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10520
      TabIndex        =   40
      Top             =   6660
      Width           =   1185
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11720
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2430
         Index           =   1
         Left            =   60
         TabIndex        =   2
         Top             =   3600
         Width           =   11500
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียด"
            Height          =   375
            Left            =   2130
            TabIndex        =   44
            Top             =   1980
            Width           =   1485
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "บันทึกยึด/คืนเงินประกัน"
            Height          =   375
            Left            =   120
            TabIndex        =   43
            Top             =   1980
            Width           =   1965
         End
         Begin VB.CommandButton cmdDetailAccount 
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   375
            Left            =   3660
            TabIndex        =   42
            Top             =   1980
            Width           =   1935
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1470
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   150
            Width           =   975
         End
         Begin GridEX20.GridEX grdData2 
            Height          =   1440
            Left            =   120
            TabIndex        =   4
            Top             =   510
            Width           =   11235
            _ExtentX        =   19817
            _ExtentY        =   2540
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
            FormatStyle(1)  =   "frmACCS235.frx":0000
            FormatStyle(2)  =   "frmACCS235.frx":015C
            FormatStyle(3)  =   "frmACCS235.frx":020C
            FormatStyle(4)  =   "frmACCS235.frx":02C0
            FormatStyle(5)  =   "frmACCS235.frx":0398
            FormatStyle(6)  =   "frmACCS235.frx":0450
            FormatStyle(7)  =   "frmACCS235.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS235.frx":0550
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเงินประกัน"
            Height          =   195
            Left            =   150
            TabIndex        =   5
            Top             =   210
            Width           =   1230
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2430
         Index           =   0
         Left            =   195
         TabIndex        =   27
         Top             =   3780
         Width           =   11505
         Begin EMS.SmartTextBox txtEmployeeOrg 
            Height          =   315
            Left            =   2820
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   510
            Width           =   3900
            _ExtentX        =   6879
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
         Begin EMS.SmartTextBox txtRpCrtAmt 
            Height          =   315
            Left            =   8880
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   510
            Width           =   1725
            _ExtentX        =   3043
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
         Begin EMS.SmartTextBox txtEmployeeName 
            Height          =   315
            Left            =   2820
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   900
            Width           =   3900
            _ExtentX        =   6879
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
         Begin EMS.SmartTextBox txtEmployeeBudgetYear 
            Height          =   315
            Left            =   2820
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   1290
            Width           =   1005
            _ExtentX        =   1773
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
         Begin EMS.SmartTextBox txtCfCrtAmt 
            Height          =   315
            Left            =   8880
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   900
            Width           =   1725
            _ExtentX        =   3043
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
         Begin EMS.SmartTextBox txtBalanceAmt 
            Height          =   315
            Left            =   8880
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   1290
            Width           =   1725
            _ExtentX        =   3043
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
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "คงเหลือทั้งสิ้น"
            Height          =   195
            Left            =   7845
            TabIndex        =   39
            Top             =   1350
            Width           =   930
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ยึดได้ทั้งสิ้น"
            Height          =   195
            Left            =   7980
            TabIndex        =   38
            Top             =   960
            Width           =   795
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลูกจ้าง/พนักงานราชการของหน่วยงาน"
            Height          =   195
            Left            =   105
            TabIndex        =   37
            Top             =   570
            Width           =   2610
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลูกจ้างประจำปีงบประมาณ"
            Height          =   195
            Left            =   975
            TabIndex        =   36
            Top             =   1350
            Width           =   1740
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จ่ายคืนแล้วทั้งสิ้น"
            Height          =   195
            Left            =   7590
            TabIndex        =   35
            Top             =   570
            Width           =   1185
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อลูกจ้าง/พนักงานราชการ"
            Height          =   195
            Left            =   855
            TabIndex        =   34
            Top             =   960
            Width           =   1860
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1080
         Left            =   90
         TabIndex        =   8
         Top             =   180
         Width           =   11535
         Begin EMS.ComboSelect cboEmployee 
            Height          =   315
            Left            =   5910
            TabIndex        =   41
            Top             =   210
            Width           =   3225
            _ExtentX        =   5689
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
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10035
            TabIndex        =   11
            Top             =   180
            Width           =   1185
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10035
            TabIndex        =   10
            Top             =   600
            Width           =   1185
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   3525
            TabIndex        =   9
            Top             =   620
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgetyear 
            Height          =   315
            Left            =   2820
            TabIndex        =   12
            Top             =   240
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3930
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   630
            Width           =   5190
            _ExtentX        =   9155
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
            Left            =   2820
            TabIndex        =   14
            Top             =   630
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อลูกจ้าง/พนักงานราชการ"
            Height          =   195
            Left            =   4005
            TabIndex        =   17
            Top             =   270
            Width           =   1860
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลูกจ้างประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1005
            TabIndex        =   16
            Top             =   300
            Width           =   1740
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลูกจ้าง/พนักงานราชการของหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   135
            TabIndex        =   15
            Top             =   683
            Width           =   2610
         End
      End
      Begin GridEX20.GridEX grdData1 
         Height          =   2040
         Left            =   90
         TabIndex        =   7
         Top             =   1290
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   3598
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
         FormatStyle(1)  =   "frmACCS235.frx":0728
         FormatStyle(2)  =   "frmACCS235.frx":0884
         FormatStyle(3)  =   "frmACCS235.frx":0934
         FormatStyle(4)  =   "frmACCS235.frx":09E8
         FormatStyle(5)  =   "frmACCS235.frx":0AC0
         FormatStyle(6)  =   "frmACCS235.frx":0B78
         FormatStyle(7)  =   "frmACCS235.frx":0C58
         ImageCount      =   0
         PrinterProperties=   "frmACCS235.frx":0C78
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   90
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   3390
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   794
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   18
         Top             =   6140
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
            BorderStyle     =   0
            BorderColor     =   16777215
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
            BorderStyle     =   0
            BorderColor     =   16777215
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
            Top             =   90
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
            BorderStyle     =   0
            BorderColor     =   16777215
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
            TabIndex        =   26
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
            TabIndex        =   25
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   1
            Left            =   2760
            TabIndex        =   24
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   23
            Top             =   120
            Width           =   435
         End
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์แบบ EF25"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   6660
      Width           =   1545
   End
End
Attribute VB_Name = "frmACCS235"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS235"
Private Const SCREEN_ID = "ACCS235"
Private Const TITLE_NAME = "ทะเบียนคุมเงินประกันตัวลูกจ้าง"

Private Const MENU_NAME_0 = "รายละเอียดบัญชีย่อยเงินประกันตัวลูกจ้าง"
Private Const MENU_NAME_1 = "ข้อมูลบัญชีย่อยลูกจ้าง"

Private Enum COL
   C_SEQ = 0
   C_EMP_NAME
   C_EMP_POS
   C_EMP_AMT
   C_RE_EMP_AMT
   C_BALANCE_AMT
   C_EMP_BB_ID
   C_BUDGET_YEAR
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_CARD_ID
   C_RP_EMP_AMT
   C_CF_EMP_AMT
   C_COUNT
End Enum

Private Enum COL_2
   C_REF_BUDGET_YEAR
   C_DOC_DATE
   C_DOC_NO
   C_STATUS
   C_REF_DOC_NO
   C_REMARK
   C_AMT
   C_RCP_AMT
   C_EMP_BAIL_ID
   C_EMP_BAIL_RE_ID
   C_EMP_BAIL_FLAG
   C_WD_ID
   C_RCP_ID
   C_COUNT
End Enum

Private mCOll_1 As Collection
Private mCOll_2 As Collection
Private mCOll_3 As Collection
Private mClsOrg As clsOrg
Private mCreaditor() As CreditorType
Private mGridEX1 As CGridEX
Private mArray1 As CgrdArray
Private mGridEX2 As CGridEX
Private mArray2 As CgrdArray
Private mArray_cbo As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private bFlagRebind As Boolean
Private mTmpID As String
Private mEmpBBID As String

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

Private Sub cboEmployee_Click()
On Error GoTo ErrHandle
   
   Call ChangeCondition

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEmployee_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle

   Call OnCboStatusChange
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call OnCboStatusChange
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle


   Dim frm As frmACCS236
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS236
   
   frm.pEmployeeName = txtEmployeeName.Text
   frm.pEmployeePos = mArray1(grdData1.Row, COL.C_EMP_POS)
   frm.pBudgetYear = txtBudgetyear.Text
   frm.pOrgID = mskOrgCode.tag
   frm.pEmpId = mArray2(grdData2.Row, COL_2.C_EMP_BAIL_ID)
   frm.pEmpReId = mArray2(grdData2.Row, COL_2.C_EMP_BAIL_RE_ID)
   frm.pEmpBbId = mArray1(grdData1.Row, COL.C_EMP_BB_ID)
   frm.pImode = Add

   Call Openform_Child(frm, frmMain.hwnd)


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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearField(True)
   mLock.UnlockUI
   If txtBudgetyear.Visible And txtBudgetyear.Enabled Then
      txtBudgetyear.SetFocus
   End If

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

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle


   Dim frm As frmACCS236
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS236

   frm.pEmployeeName = txtEmployeeName.Text
   frm.pEmployeePos = mArray1(grdData1.Row, COL.C_EMP_POS)
   frm.pBudgetYear = txtBudgetyear.Text
   frm.pOrgID = mskOrgCode.tag
   frm.pEmpId = mArray2(grdData2.Row, COL_2.C_EMP_BAIL_ID)
   frm.pEmpReId = mArray2(grdData2.Row, COL_2.C_EMP_BAIL_RE_ID)
   frm.pEmpBbId = mArray1(grdData1.Row, COL.C_EMP_BB_ID)
   
   frm.pImode = Ready

   Call Openform_Child(frm, frmMain.hwnd)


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

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If cboStatus.listindex = 0 Then 'รับ
    If Not frm.SelectCancel Then
         Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A203"
         frm2.P_DOC_ID = mArray2(grdData2.Row, COL_2.C_RCP_ID)
         frm2.P_SERVICE_OPTION = frm.serviceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 Else 'ยึด / คืน
      If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         If Not mArray2(grdData2.Row, COL_2.C_WD_ID) = "" Then
            frm2.P_DOC_TYPE = "A207"
            frm2.P_DOC_ID = mArray2(grdData2.Row, COL_2.C_WD_ID)
         Else
            frm2.P_DOC_TYPE = "A210"
            frm2.P_DOC_ID = mArray2(grdData2.Row, COL_2.C_EMP_BAIL_RE_ID)
         End If
         frm2.P_SERVICE_OPTION = frm.serviceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
  End If
  
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mClsOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   Call loadCboEmployee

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim clsRep As clsReport
   Dim mErrCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Load frmPreview
         
   Set clsRep = New clsRptACCF225
   Set clsRep.VSPrinter = frmPreview.mSVSP
   Call clsRep.AddParam(mskOrgCode.tag, "ORG_ID")
   Call clsRep.AddParam(txtBudgetyear.Text, "BUDGET_YEAR")
   Call clsRep.AddParam(mArray1(grdData1.Row, COL.C_EMP_BB_ID), "EMP_BB_ID")
   Call clsRep.AddParam(mArray1(grdData1.Row, COL.C_EMP_NAME), "EMP_NAME")
   Call clsRep.AddParam("ACCF225", "SCREEN_ID")
   
   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   Call GetData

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

Private Function A2_LstEmployeeBailDTL() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim tmpArray As CgrdArray
   Dim tmpArray2 As CgrdArray
   Dim sEMP_BB_ID As String
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim pData() As String
   Dim i As Long
   Dim j As Long

   mArray1.Clear
   Set mCOll_1 = New Collection
   Set mCOll_2 = New Collection
   Set mCOll_3 = New Collection
   Set tmpArray = New CgrdArray
   Set tmpArray2 = New CgrdArray
   Call tmpArray.Init(COL_2.C_COUNT)
   Call tmpArray2.Init(COL_2.C_COUNT)
   
   sEMP_BB_ID = mArray_cbo(cboEmployee.listindex + 1, COL_EMPLOYEE_BAIL.C_EMP_BB_ID)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetyear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BB_ID", sEMP_BB_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstEmployeeBailDTL", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.C_COUNT) As String
      Call cls.SetValue(i, "RECORD")
      pData(COL.C_SEQ) = i + 1
      pData(COL.C_EMP_BB_ID) = cls.GetValue(i)
      pData(COL.C_EMP_NAME) = cls.GetValue(i)
      pData(COL.C_EMP_POS) = cls.GetValue(i)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(i)
      pData(COL.C_CARD_ID) = cls.GetValue(i)
      pData(COL.C_EMP_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_RE_EMP_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_BALANCE_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_CREATE_USER) = cls.GetValue(i)
      pData(COL.C_UPDATE_USER) = cls.GetValue(i)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(i))
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(i))
      pData(COL.C_RP_EMP_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_CF_EMP_AMT) = Format_Money(cls.GetValue(i))
      
      txtEmployeeOrg.Text = txtOrgName.Text
      txtEmployeeName.Text = pData(COL.C_EMP_NAME)
      txtEmployeeBudgetYear.Text = pData(COL.C_BUDGET_YEAR)
      txtRpCrtAmt.Text = pData(COL.C_RP_EMP_AMT)
      txtCfCrtAmt.Text = pData(COL.C_CF_EMP_AMT)
      txtBalanceAmt.Text = pData(COL.C_BALANCE_AMT)
      txtCreateUser.Text = pData(COL.C_CREATE_USER)
      txtCreateDate.Text = pData(COL.C_CREATE_DATETIME)
      txtUpdateUser.Text = pData(COL.C_UPDATE_USER)
      txtUpdateDate.Text = pData(COL.C_UPDATE_DATETIME)
      mEmpBBID = pData(COL.C_EMP_BB_ID)
      
      mArray1.Add pData

      '-----------------------------/* แสดงข้อมูลบัญชีย่อย รับ*/ ----------------------------------
      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_2.C_COUNT)
      Call tmpArray2.Init(COL_2.C_COUNT)
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "REC_COUNT_2[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_2.C_COUNT, rcode)
      For j = 0 To rowcount2 - 1
         ReDim pData(0 To COL_2.C_COUNT) As String
         Call cls2.SetValue(j, "RECORD_2[" & i & "]")
         pData(COL_2.C_EMP_BAIL_ID) = cls2.GetValue(j)
         pData(COL_2.C_REF_BUDGET_YEAR) = cls2.GetValue(j)
         pData(COL_2.C_DOC_DATE) = ThaiDate(cls2.GetValue(j))
         pData(COL_2.C_DOC_NO) = cls2.GetValue(j)
         pData(COL_2.C_STATUS) = cls2.GetValue(j)
         pData(COL_2.C_REMARK) = cls2.GetValue(j)
         pData(COL_2.C_AMT) = Format_Money(cls2.GetValue(j))
         pData(COL_2.C_RCP_ID) = cls2.GetValue(j)
         tmpArray.Add pData
      Next j
      Call CloneMarray(tmpArray, tmpArray2)
      mCOll_1.Add tmpArray2
      

      '-----------------------------/* แสดงข้อมูลบัญชีย่อย คืน*/ ----------------------------------
      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_2.C_COUNT)
      Call tmpArray2.Init(COL_2.C_COUNT)
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "REC_COUNT_3[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_2.C_COUNT, rcode)
      For j = 0 To rowcount2 - 1
         ReDim pData(0 To COL_2.C_COUNT) As String
         Call cls2.SetValue(j, "RECORD_3[" & i & "]")
         pData(COL_2.C_EMP_BAIL_ID) = cls2.GetValue(j)
         pData(COL_2.C_EMP_BAIL_RE_ID) = cls2.GetValue(j)
         pData(COL_2.C_REF_BUDGET_YEAR) = cls2.GetValue(j)
         pData(COL_2.C_DOC_DATE) = ThaiDate(cls2.GetValue(j))
         pData(COL_2.C_DOC_NO) = cls2.GetValue(j)
         pData(COL_2.C_AMT) = Format_Money(cls2.GetValue(j))
         pData(COL_2.C_RCP_AMT) = Format_Money(cls2.GetValue(j))
         pData(COL_2.C_EMP_BAIL_FLAG) = cls2.GetValue(j)
         pData(COL_2.C_WD_ID) = cls2.GetValue(j)
         
         tmpArray.Add pData
      Next j
      Call CloneMarray(tmpArray, tmpArray2)
      mCOll_2.Add tmpArray2


      '-----------------------------/* แสดงข้อมูลบัญชีย่อย เจ้าหนี้ยึด*/ ----------------------------------
      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_2.C_COUNT)
      Call tmpArray2.Init(COL_2.C_COUNT)
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "REC_COUNT_4[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_2.C_COUNT, rcode)
      For j = 0 To rowcount2 - 1
         ReDim pData(0 To COL_2.C_COUNT) As String
         Call cls2.SetValue(j, "RECORD_4[" & i & "]")
         pData(COL_2.C_EMP_BAIL_ID) = cls2.GetValue(j)
         pData(COL_2.C_EMP_BAIL_RE_ID) = cls2.GetValue(j)
         pData(COL_2.C_REF_BUDGET_YEAR) = cls2.GetValue(j)
         pData(COL_2.C_DOC_DATE) = ThaiDate(cls2.GetValue(j))
         pData(COL_2.C_REF_DOC_NO) = cls2.GetValue(j)
         pData(COL_2.C_REMARK) = cls2.GetValue(j)
         pData(COL_2.C_AMT) = Format_Money(cls2.GetValue(j))
         pData(COL_2.C_RCP_AMT) = Format_Money(cls2.GetValue(j))
         pData(COL_2.C_EMP_BAIL_FLAG) = cls2.GetValue(j)
         
         tmpArray.Add pData
      Next j
      Call CloneMarray(tmpArray, tmpArray2)
      mCOll_3.Add tmpArray2

   Next i

   A2_LstEmployeeBailDTL = True

BEFORE_EXIT:
   mArray2.Clear
   bFlagRebind = False
   mGridEX1.Rebind
   bFlagRebind = True
   mGridEX2.Rebind
   Call FocusGrid
   Set tmpArray = Nothing
   Set tmpArray2 = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set tmpArray = Nothing
   Set tmpArray2 = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmployeeBailDTL")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmployeeBailDTL", gErrhandler.LastErrMsg
End Function

Public Sub RefreshData(Optional cboListindex As Long = 2)
On Error GoTo ErrHandle

   If Not A2_LstEmployeeBailDTL Then
      Call SetIMode(Initial)
      GoTo BEFORE_EXIT
   End If

   Call SetIMode(Ready)
   Call FocusGrid(cboListindex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshData")
   err.Raise gErrhandler.LastErrNo, "RefreshData", gErrhandler.LastErrMsg
End Sub

Private Sub GetData()
On Error GoTo ErrHandle

   Call mLock.LockFilling
   If Not A2_LstEmployeeBailDTL Then
      mLock.UnlockUI
      If txtBudgetyear.Visible And txtBudgetyear.Enabled Then
         txtBudgetyear.SetFocus
      End If
      Call SetIMode(Initial)
      GoTo BEFORE_EXIT
   End If
   
   Call SetIMode(Ready)
   
   Call mLock.UnLockFilling

   Call FocusGrid

BEFORE_EXIT:
   Call mLock.UnLockFilling
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "Getdata")
   err.Raise gErrhandler.LastErrNo, "Getdata", gErrhandler.LastErrMsg
End Sub

'==================================== Event ====================================
Private Sub Form_Activate()
On Error GoTo ErrHandle

   Call Refresh_Tab_Control(Me)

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdAdd.tag = "ADD"
   cmdDetail.tag = "DETAIL"
   cmdPrint.tag = "PRINT"
   Call InitForm_Style(Me, True, True)

   bFromLoad = True

   Call SetUI
   SendKeys "{Tab}"
   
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

Private Sub Set_TabMenu()
On Error GoTo ErrHandle
   Dim i As Long
   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
   End With

   Call stbMainMenu.ZOrder(1)

   For i = 0 To FrameTab.count - 1
      With FrameTab(i)
         .Width = grdData1.Width
         .Height = 2430
         .Top = 3740
         .Left = grdData1.Left
         .BackColor = COLOR_TAB_PANEL
         .BorderStyle = 1
         .Caption = ""
      End With
   Next i


   stbMainMenu.ShowMenu
   Call stbMainMenu.Click_Tab(0)
   stbMainMenu.TabStop = False


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mArray1.ItemCount > 0 Then
      mArray1.Clear
      mGridEX1.Rebind
   End If

   If mArray2.ItemCount > 0 Then
      mArray2.Clear
      mGridEX2.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional bClearCOndition As Boolean = False)
On Error GoTo ErrHandle
   Dim ctl As control


   For Each ctl In Me.Controls
      If ctl.name = mskOrgCode.name Or ctl.name = txtOrgName.name _
         Or ctl.name = txtBudgetyear.name Or ctl.name = cboEmployee.name Then

         If bClearCOndition Then Call ClearControlData(ctl)

      Else
         Call ClearControlData(ctl)
      End If
   Next ctl

   Call ClearGrid
   If bClearCOndition Then
      Call DefaultOrg
      cboStatus.listindex = -1
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub OnOrgChange()
On Error GoTo ErrHandle

   Call loadCboEmployee

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOrgChange")
   err.Raise gErrhandler.LastErrNo, "OnOrgChange", gErrhandler.LastErrMsg
End Sub
Private Sub DefaultOrg()
On Error GoTo ErrHandle

   Set mClsOrg = New clsOrg


   mskOrgCode.Text = Format_Org(gUser.org_fullcode)
   mskOrgCode.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   txtBudgetyear.Text = gUser.Default_Budget_Year

   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
   
   Call loadCboEmployee

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultORG")
   err.Raise gErrhandler.LastErrNo, "DefaultORG", gErrhandler.LastErrMsg
End Sub

Private Sub LoadCbo()
On Error GoTo ErrHandle

   Call DefaultOrg
   txtBudgetyear.Text = gUser.Default_Budget_Year
   Call loadCboEmployee

   cboStatus.Clear
   cboStatus.AddItem "รับ"
   cboStatus.AddItem "คืน"
   cboStatus.AddItem "ยึด"
   cboStatus.listindex = 0


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   err.Raise gErrhandler.LastErrNo, "LoadCbo", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Not AccValidate_BudgetYear(txtBudgetyear.Text, "ลูกจ้างประจำปีงบประมาณ", True) Then
      mLock.UnlockUI
      If txtBudgetyear.Visible And txtBudgetyear.Enabled Then
         txtBudgetyear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, "ลูกจ้าง/พนักงานราชการของหน่วยงาน", True) Then
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboEmployee.ListCount = 0 Then
      Call loadCboEmployee
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function loadCboEmployee() As Boolean
On Error GoTo ErrHandle

   loadCboEmployee = False

   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, "ลูกจ้าง/พนักงานราชการของหน่วยงาน", True) Then
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not LoadCboSelectEmployeeBail(cboEmployee, mskOrgCode.tag, mArray_cbo, False, False) Then
      GoTo BEFORE_EXIT
   End If

   loadCboEmployee = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadCboEmployee")
   err.Raise gErrhandler.LastErrNo, "loadCboEmployee", gErrhandler.LastErrMsg
End Function

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer

   Set mArray_cbo = New CgrdArray
   Call mArray_cbo.Init(COL_EMPLOYEE_BAIL.C_COUNT)

   Call InitGrid1
   Call InitGrid2
   Call Set_TabMenu
   Call LoadCbo
    i = 0
   Call SetSmartTextBoxProperty(txtBudgetyear, i, , eNumberOnly, 4)
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetCtrlProperty(cboEmployee, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData1, i)
   Call SetCtrlProperty(stbMainMenu, i, False)
   Call SetCtrlProperty(cboStatus, i)
   Call SetCtrlProperty(grdData2, i)
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdDetail, i)
   Call SetCtrlProperty(cmdPrint, i)
   Call SetCtrlProperty(cmdExit, i)

   Call SetIMode(Initial)
   stbMainMenu.TabStop = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mArray1 = Nothing
   Set mArray2 = Nothing
   Set mGridEX1 = Nothing
   Set mGridEX2 = Nothing
   Set mLock = Nothing
   Set mCOll_1 = Nothing
   Set mCOll_2 = Nothing
   Set mCOll_3 = Nothing
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call FocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

      If cboStatus.Text = "คืน" Then
         Dim Row As Long
         Dim sWdId As String
         
         Row = grdData2.Row
         
         If Row <= 0 Or mArray2.ItemCount <= 0 Then GoTo BEFORE_EXIT

         sWdId = mArray2(Row, COL_2.C_WD_ID)

         If sWdId <> "" Then
            cmdDetail.Enabled = False
         Else
            cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
         End If
      End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   Set mClsOrg = New clsOrg
   ReDim mCreaditor(0) As CreditorType
   mskOrgCode.tag = ""
   txtOrgName.Text = ""
   Call ChangeCondition
   cboEmployee.Clear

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

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Set mClsOrg = New clsOrg
   If Not GetOrg_Acc(mClsOrg, mskOrgCode) Then GoTo BEFORE_EXIT
   txtOrgName.Text = mClsOrg.org_name

   Call OnOrgChange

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

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle

   Dim i As Long

   For i = 0 To FrameTab.count - 1
      FrameTab(i).Visible = False
   Next i
   FrameTab(Index).Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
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

Private Sub InitGrid1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mGridEX1 = New CGridEX
   Set mArray1 = New CgrdArray

   Call Grid_Init_Default(grdData1, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อลูกจ้าง/พนักงานราชการ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่งลูกจ้าง/พนักงานราชการ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกัน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด/คืน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงเหลือ", 5, jgexAlignRight)

   m_TotalWidth = 30

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 480)


   Call mArray1.Init(COL.C_COUNT)
   Call mGridEX1.InitObject(grdData1, mArray1, , False)

   mGridEX1.AutoSortColumn = False
   mGridEX1.NotColumnResize = True
   grdData1.AllowEdit = False
   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub
Private Sub EnableCondition(bVal As Boolean)
On Error GoTo ErrHandle

   mskOrgCode.Enabled = bVal
   cmdOrg.Enabled = bVal
   txtBudgetyear.Locked = Not bVal

   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCondition")
   err.Raise gErrhandler.LastErrNo, "EnableCondition", gErrhandler.LastErrMsg
End Sub
Private Sub ChangeCondition()
On Error GoTo ErrHandle
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call SetIMode(Initial, False)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeCondition")
   err.Raise gErrhandler.LastErrNo, "ChangeCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SetIMode(sMode As Enum_ScrMode, Optional bClearCOndition As Boolean = False)
On Error GoTo ErrHandle

   iMode = sMode
   Call SetMode(Me, sMode)

   Select Case sMode
      Case Initial
            OnCboStatusChange
            cmdAdd.Visible = False
            cmdDetail.Visible = False
            Call ClearField(bClearCOndition)
            EnableCondition (True)
            cboStatus.Enabled = False
            grdData2.TabStop = False
            grdData1.TabStop = False
            cmdDetailAccount.Visible = False
            cmdDetailAccount.Enabled = False
            

      Case Add, edit
            cboStatus.Enabled = False
            EnableCondition (False)
            grdData2.TabStop = True
            grdData1.TabStop = True
            cmdDetailAccount.Visible = False
            cmdDetailAccount.Enabled = False

      Case Ready
            cboStatus.Enabled = True
            EnableCondition (True)
            grdData2.TabStop = True
            grdData1.TabStop = True
            cmdDetailAccount.Visible = True
            cmdDetailAccount.Enabled = True
            
    
         If gUser.ORG_ID <> mskOrgCode.tag Then
               cmdAdd.Visible = False
         Else
               cmdAdd.Visible = True
         End If
   End Select
   



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray

   Call Grid_Init_Default(grdData2, True, True, True)

   If cboStatus.Text = "ยึด" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่ยึด", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ยึด", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 0, jgexAlignLeft, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 2, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 3, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด", 2, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกันที่รับ", 2, jgexAlignRight)
   ElseIf cboStatus.Text = "คืน" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่คืน", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่คืน", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จ / เอกสารขอถอนคืน", 3, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 0, jgexAlignLeft, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 0, jgexAlignLeft, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่คืน", 3, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกันที่รับ", 3, jgexAlignRight)
   ElseIf cboStatus.Text = "รับ" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่รับ", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับ", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 0, jgexAlignLeft, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 7, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 2, jgexAlignRight)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่รับ", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับ", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 2, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเงินประกัน", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 0, jgexAlignLeft, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 7, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 2, jgexAlignRight)
   End If
   m_TotalWidth = 13

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)

   Call mArray2.Init(COL_2.C_COUNT)
   Call mGridEX2.InitObject(grdData2, mArray2, , False)

   mGridEX2.AutoSortColumn = False
   mGridEX2.NotColumnResize = True
   grdData2.AllowEdit = False
   grdData2.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   Call ChangeCondition

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetyear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub FocusGrid(Optional cboListindex As Long = 0)
On Error GoTo ErrHandle

   Dim Row As Long

   Row = grdData1.Row
   If Row <= 0 Or mArray1.ItemCount <= 0 Then GoTo BEFORE_EXIT

   txtCreateDate.Text = mArray1(Row, COL.C_CREATE_DATETIME)
   txtCreateUser.Text = mArray1(Row, COL.C_CREATE_USER)
   txtUpdateDate.Text = mArray1(Row, COL.C_UPDATE_DATETIME)
   txtUpdateUser.Text = mArray1(Row, COL.C_UPDATE_USER)

   txtEmployeeBudgetYear.Text = mArray1(Row, COL.C_BUDGET_YEAR)
   txtEmployeeName.Text = mArray1(Row, COL.C_EMP_NAME)
   txtEmployeeOrg.Text = txtOrgName.Text

   txtRpCrtAmt.Text = mArray1(Row, COL.C_RP_EMP_AMT)
   txtCfCrtAmt.Text = mArray1(Row, COL.C_CF_EMP_AMT)
   txtBalanceAmt.Text = mArray1(Row, COL.C_BALANCE_AMT)
   Call mLock.LockFilling
   cboStatus.listindex = cboListindex
   Call mLock.UnLockFilling
   Call OnCboStatusChange

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub
Private Sub OnCboStatusChange()
On Error GoTo ErrHandle

   Dim Row As Long


   If mLock.IsFilling Then GoTo BEFORE_EXIT

   Row = grdData1.Row

   If Row <= 0 Then
      cmdDetail.Visible = False
      cmdDetailAccount.Visible = False
      GoTo BEFORE_EXIT
   End If

   
   Call InitGrid2
   
   If mEmpBBID <> mTmpID Then
      GoTo BEFORE_EXIT
   End If

   Select Case cboStatus.listindex
      Case 0
         cmdDetail.Visible = False
         cmdDetailAccount.Visible = True
         cmdDetailAccount.Enabled = True
         Call CloneMarray(mCOll_1(Row), mArray2)
         
      Case 1
         cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
         Call CloneMarray(mCOll_2(Row), mArray2)
         cmdDetail.Visible = mArray2.ItemCount > 0
         cmdDetailAccount.Visible = mArray2.ItemCount > 0
         cmdDetailAccount.Enabled = mArray2.ItemCount > 0

         
      Case 2
         cmdDetail.Enabled = cBoolTag(cmdDetail.tag)
         Call CloneMarray(mCOll_3(Row), mArray2)
         cmdDetail.Visible = mArray2.ItemCount > 0
           cmdDetailAccount.Visible = mArray2.ItemCount > 0
         cmdDetailAccount.Enabled = mArray2.ItemCount > 0
         
         
      Case Else
         mArray2.Clear
         
   End Select
      
   mGridEX2.Rebind

BEFORE_EXIT:
   mEmpBBID = mTmpID
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboStatusChange")
   err.Raise gErrhandler.LastErrNo, "OnCboStatusChange", gErrhandler.LastErrMsg
End Sub


