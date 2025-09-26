VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS201
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "c"
   ClientHeight    =   7365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7365
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetailAccount
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   4320
      TabIndex        =   71
      Top             =   6720
      Width           =   1905
   End
   Begin VB.CommandButton cmdSendBack
      Caption         =   "ส่งกลับ"
      Height          =   375
      Left            =   2880
      TabIndex        =   67
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8880
      TabIndex        =   35
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1440
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1
      BackColor       =   &H00FFFFFF&
      Height          =   6660
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame3
         BackColor       =   &H00FFFFFF&
         Height          =   1395
         Left            =   100
         TabIndex        =   40
         Top             =   120
         Width           =   11450
         Begin VB.CommandButton cmdClear
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9980
            TabIndex        =   59
            Top             =   600
            Width           =   1300
         End
         Begin VB.CommandButton cmdShowData
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9980
            TabIndex        =   56
            Top             =   150
            Width           =   1300
         End
         Begin VB.CommandButton cmdOrgTo
            Caption         =   "..."
            Height          =   320
            Left            =   6510
            TabIndex        =   54
            Top             =   957
            Width           =   375
         End
         Begin VB.CommandButton cmdOrgFrom
            Caption         =   "..."
            Height          =   320
            Left            =   1860
            TabIndex        =   50
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdType
            Caption         =   "..."
            Height          =   320
            Left            =   9450
            TabIndex        =   46
            Top             =   567
            Width           =   375
         End
         Begin VB.ComboBox cboMonth
            Height          =   315
            Left            =   5760
            Style           =   2  'Dropdown List
            TabIndex        =   44
            Top             =   180
            Width           =   1935
         End
         Begin VB.ComboBox cbotype
            Height          =   315
            Left            =   1110
            Style           =   2  'Dropdown List
            TabIndex        =   43
            Top             =   570
            Width           =   2205
         End
         Begin EMS.SmartTextBox txtYear
            Height          =   315
            Left            =   1830
            TabIndex        =   42
            Top             =   180
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtTypeName
            Height          =   315
            Left            =   5760
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   570
            Width           =   3675
            _ExtentX        =   6482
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
         Begin MSMask.MaskEdBox mskOrgFrom
            Height          =   345
            Left            =   1110
            TabIndex        =   49
            Top             =   945
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   609
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgNameFrom
            Height          =   315
            Left            =   2280
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   960
            Width           =   2895
            _ExtentX        =   5106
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
         Begin MSMask.MaskEdBox mskOrgTo
            Height          =   345
            Left            =   5760
            TabIndex        =   53
            Top             =   945
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   609
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgNameTo
            Height          =   315
            Left            =   6930
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   960
            Width           =   2895
            _ExtentX        =   5106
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
         Begin VB.Label lblOrgTo
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   5490
            TabIndex        =   52
            Top             =   1020
            Width           =   180
         End
         Begin VB.Label lblOrgFrom
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            Height          =   195
            Left            =   330
            TabIndex        =   48
            Top             =   1020
            Width           =   690
         End
         Begin VB.Label lblRevenueType
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับ"
            Height          =   195
            Left            =   4650
            TabIndex        =   45
            Top             =   630
            Width           =   1020
         End
         Begin VB.Label lblMonth
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายรับประจำเดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4380
            TabIndex        =   0
            Top             =   240
            Width           =   1290
         End
         Begin VB.Label lblType
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   555
            TabIndex        =   1
            Top             =   630
            Width           =   465
         End
         Begin VB.Label lblYear
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายรับของปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   41
            Top             =   240
            Width           =   1590
         End
      End
      Begin VB.Frame Frame4
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   8
         Top             =   6140
         Width           =   11415
         Begin EMS.SmartTextBox txtUpdateDate
            Height          =   315
            Left            =   9480
            TabIndex        =   9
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
            Left            =   6480
            TabIndex        =   10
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
            TabIndex        =   11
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
            TabIndex        =   12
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
            Left            =   5760
            TabIndex        =   16
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   15
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   14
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
            TabIndex        =   13
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Fradetail
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         Height          =   2685
         Left            =   100
         TabIndex        =   3
         Top             =   3450
         Width           =   11450
         Begin VB.CommandButton cmdDetail
            Caption         =   "รายละเอียดเอกสารอ้างอิง"
            Height          =   375
            Left            =   9425
            TabIndex        =   66
            Top             =   1020
            Width           =   1905
         End
         Begin EMS.SmartTextBox txtGF16NO
            Height          =   315
            Left            =   7710
            TabIndex        =   65
            Top             =   1080
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.ComboSelect cboOfficer
            Height          =   315
            Left            =   7710
            TabIndex        =   39
            Top             =   1440
            Width           =   3620
            _ExtentX        =   6376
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
         Begin EMS.SmartTextBox txtGF15NO
            Height          =   315
            Left            =   7710
            TabIndex        =   34
            Top             =   720
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.CommandButton cmdDate
            Height          =   300
            Left            =   8850
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   360
            Width           =   375
         End
         Begin EMS.SmartTextBox txtPosition
            Height          =   315
            Left            =   7710
            TabIndex        =   28
            Top             =   1800
            Width           =   3620
            _ExtentX        =   6376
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
         Begin EMS.SmartTextBox txtDetail
            Height          =   315
            Left            =   7710
            TabIndex        =   24
            Top             =   2160
            Width           =   3620
            _ExtentX        =   6376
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
         Begin EMS.SmartTextBox txtMoney
            Height          =   315
            Left            =   1725
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   1800
            Width           =   1750
            _ExtentX        =   3096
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
         Begin EMS.SmartTextBox txtType
            Height          =   315
            Left            =   1725
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   1440
            Width           =   3700
            _ExtentX        =   6535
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
         Begin EMS.SmartTextBox txtSendDate
            Height          =   315
            Left            =   4465
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   720
            Width           =   960
            _ExtentX        =   1693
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
         Begin EMS.SmartTextBox txtDivision
            Height          =   315
            Left            =   1725
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   360
            Width           =   3700
            _ExtentX        =   6535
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
            Left            =   7710
            TabIndex        =   32
            Top             =   360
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
         Begin EMS.SmartTextBox txtSendName
            Height          =   315
            Left            =   1725
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   2160
            Width           =   3700
            _ExtentX        =   6535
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
         Begin EMS.SmartTextBox txtSendNo
            Height          =   315
            Left            =   1725
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   720
            Width           =   1750
            _ExtentX        =   3096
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
         Begin EMS.SmartTextBox txtPayIn
            Height          =   315
            Left            =   1725
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   1080
            Width           =   1750
            _ExtentX        =   3096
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
         Begin EMS.SmartTextBox txtRoDate
            Height          =   315
            Left            =   4465
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   1080
            Width           =   960
            _ExtentX        =   1693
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
         Begin EMS.SmartTextBox txtRecBudgetYear
            Height          =   315
            Left            =   10730
            TabIndex        =   70
            TabStop         =   0   'False
            Top             =   360
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblRoDate
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ RO"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3765
            TabIndex        =   69
            Top             =   1140
            Width           =   600
         End
         Begin VB.Label lblGF16NO
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ GF16 (ส่วนกลาง)"
            Height          =   195
            Left            =   6060
            TabIndex        =   64
            Top             =   1140
            Width           =   1575
         End
         Begin VB.Label lblPayIn
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบ Pay in"
            Height          =   195
            Left            =   615
            TabIndex        =   63
            Top             =   1140
            Width           =   1035
         End
         Begin VB.Label lblSendNo
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารการนำส่ง"
            Height          =   195
            Left            =   135
            TabIndex        =   60
            Top             =   780
            Width           =   1515
         End
         Begin VB.Label lblSendName
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้นำส่ง"
            Height          =   195
            Left            =   990
            TabIndex        =   38
            Top             =   2220
            Width           =   660
         End
         Begin VB.Label lblPosition
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่งผู้ตรวจรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6360
            TabIndex        =   36
            Top             =   1860
            Width           =   1275
         End
         Begin VB.Label lblGF15NO
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ GF15 (ส่วนกลาง)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6075
            TabIndex        =   33
            Top             =   780
            Width           =   1560
         End
         Begin VB.Label lblRecBudgetYear
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบฯ ที่เงินเข้าคลัง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   9330
            TabIndex        =   30
            Top             =   420
            Width           =   1305
         End
         Begin VB.Label lblDetail
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   6960
            TabIndex        =   29
            Top             =   2220
            Width           =   675
         End
         Begin VB.Label lblName
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้ตรวจรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6765
            TabIndex        =   27
            Top             =   1500
            Width           =   870
         End
         Begin VB.Label lblReceiptDate
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เงินเข้ากระทรวงการคลัง"
            BeginProperty Font
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5640
            TabIndex        =   26
            Top             =   413
            Width           =   1995
         End
         Begin VB.Label lblMoney
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่นำส่ง"
            Height          =   195
            Left            =   420
            TabIndex        =   25
            Top             =   1860
            Width           =   1230
         End
         Begin VB.Label lblSendType
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับที่นำส่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   165
            TabIndex        =   6
            Top             =   1500
            Width           =   1485
         End
         Begin VB.Label lblDivision
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานที่นำส่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   495
            TabIndex        =   5
            Top             =   420
            Width           =   1155
         End
         Begin VB.Label lblSendDate
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ Pay in"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3570
            TabIndex        =   4
            Top             =   780
            Width           =   795
         End
      End
      Begin GridEX20.GridEX grdData
         Height          =   1860
         Left            =   100
         TabIndex        =   7
         Top             =   1560
         Width           =   11450
         _ExtentX        =   20188
         _ExtentY        =   3281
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
         FormatStyle(1)  =   "frmACCS201.frx":0000
         FormatStyle(2)  =   "frmACCS201.frx":015C
         FormatStyle(3)  =   "frmACCS201.frx":020C
         FormatStyle(4)  =   "frmACCS201.frx":02C0
         FormatStyle(5)  =   "frmACCS201.frx":0398
         FormatStyle(6)  =   "frmACCS201.frx":0450
         FormatStyle(7)  =   "frmACCS201.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS201.frx":0550
      End
   End
   Begin VB.CommandButton cmdCancel
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   57
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelReceive
      Caption         =   "ยกเลิกรับเงิน"
      Height          =   375
      Left            =   0
      TabIndex        =   58
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSaveReceive
      Caption         =   "บันทึกรับเงิน"
      Height          =   375
      Left            =   0
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS201"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS201"
Private Const SCREEN_ID = "ACCS201"
Private Const TITLE_NAME = "การบันทึกยืนยันรับเงินรายได้"

Private Const SAVED_TYPE = "1"
Private Const NOT_SAVED_TYPE = "2"
Private Const EF_TYPE = "EF18"

Private mLock As ClsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private mClsJournal As clsAccJournal
Private mHaveJournal As Boolean
Private mCancel As Boolean

Private Enum COL
   C_ORG_NAME = 0
   C_REC_BUDGET_YEAR
   C_SEND_TREASURY_DATE
   C_RO_DATE
   C_REVENUE_TYPE_NAME
   C_SEND_TREASURY_NO
   C_PAY_IN_NO
   C_SEND_TREASURY_AMT
   C_TREASURY_RCP_DATE
   C_RECEIVE_NAME
   C_GF13_NO
   C_GF16_NO
   C_GF15_NO
   C_GF15_CENTER_NO
   C_GF16_CENTER_NO
   C_CLOSE_BG_FLAG
   C_SEND_NAME
   C_SEND_TREASURY_ID
   C_ORG_ID
   C_REVENUE_TYPE_ID
   C_RECEIVE_POS
   C_RECEIVE_USER
   C_RECEIVE_DATETIME
   C_RECEIVE_UPD_USER
   C_RECEIVE_UPD_DATETIME
   C_SEND_ORG
   C_RECEIVE_REMARK
   C_ORG_CENTER
   C_ORG_CODE
   C_REQ_ID
   C_COUNT
End Enum
Private bFromS251 As Boolean
Private mBudgetYear As String
Private mOrgCode As String
Private bFromM201 As Boolean

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pOrgCode(sVal As String)
   mOrgCode = sVal
End Property

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   If bFromS251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ByRef retCode As Long) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pdata(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   Dim sSERVICE_OPTION As String
   Dim sBUDGET_YEAR As String
   Dim sMonth As String
   Dim sORG_CODE_FROM As String
   Dim sORG_CODE_TO As String
   Dim sTYPE As String

   LoadData = False

   mCArray.Clear

   sSERVICE_OPTION = cbotype.listindex
   Select Case sSERVICE_OPTION
      Case 0
         sSERVICE_OPTION = SAVED_TYPE
      Case 1
         sSERVICE_OPTION = NOT_SAVED_TYPE
   End Select

   sBUDGET_YEAR = Trim$(txtYear.Text)

   Call GetIndexOfCboBudgetMonth(cboMonth, sMonth)

   sORG_CODE_FROM = mskOrgFrom.Text
   If sORG_CODE_FROM <> gConstOrgFormat Then
      sORG_CODE_FROM = Replace(sORG_CODE_FROM, "-", "")
   End If

   sORG_CODE_TO = mskOrgTo.Text
   If sORG_CODE_TO <> gConstOrgFormat Then
      sORG_CODE_TO = Replace(sORG_CODE_TO, "-", "")
   End If

   sTYPE = txtTypeName.tag

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT

   If sMonth <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_MONTH", sMonth) Then GoTo BEFORE_EXIT
   End If

   If sORG_CODE_FROM <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", sORG_CODE_FROM) Then GoTo BEFORE_EXIT
   End If

   If sORG_CODE_TO <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", sORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If

   If sTYPE <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", sTYPE) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A2_LstReceiptRv", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   retCode = val(gSaSc.SASDGetValue(rcode, "RET_CODE"))

   If retCode = RET_DATA_NOT_FOUND Then
      If iMode = Initial Or iMode = Ready Then
         If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If


   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME ")
   Call cls.SetValue(COL.C_REC_BUDGET_YEAR, "REC_BUDGET_YEAR")
   Call cls.SetValue(COL.C_SEND_TREASURY_DATE, "SEND_TREASURY_DATE")
   Call cls.SetValue(COL.C_RO_DATE, "RO_DATE")
   Call cls.SetValue(COL.C_REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
   Call cls.SetValue(COL.C_SEND_TREASURY_AMT, "SEND_TREASURY_AMT")
   Call cls.SetValue(COL.C_TREASURY_RCP_DATE, "TREASURY_RCP_DATE")
   Call cls.SetValue(COL.C_RECEIVE_NAME, "RECEIVE_NAME ")
   Call cls.SetValue(COL.C_GF16_NO, "GF16_NO")
   Call cls.SetValue(COL.C_GF13_NO, "GF13_NO")
   Call cls.SetValue(COL.C_GF15_NO, "GF15_NO")
   Call cls.SetValue(COL.C_GF15_CENTER_NO, "GF15_CENTER_NO")
   Call cls.SetValue(COL.C_GF16_CENTER_NO, "GF16_CENTER_NO")
   Call cls.SetValue(COL.C_CLOSE_BG_FLAG, "CLOSE_BG_FLAG")
   Call cls.SetValue(COL.C_SEND_NAME, "SENDER_NAME ")
   Call cls.SetValue(COL.C_SEND_TREASURY_ID, "SEND_TREASURY_ID")
   Call cls.SetValue(COL.C_ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.C_REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(COL.C_RECEIVE_POS, "RECEIVE_POS")
   Call cls.SetValue(COL.C_RECEIVE_USER, "RECEIVE_USER ")
   Call cls.SetValue(COL.C_RECEIVE_DATETIME, "RECEIVE_DATETIME")
   Call cls.SetValue(COL.C_RECEIVE_UPD_USER, "RECEIVE_UPD_USER")
   Call cls.SetValue(COL.C_RECEIVE_UPD_DATETIME, "RECEIVE_UPD_DATETIME")
   Call cls.SetValue(COL.C_RECEIVE_REMARK, "RECEIVE_REMARK")
   Call cls.SetValue(COL.C_ORG_CENTER, "ORG_CENTER")
   Call cls.SetValue(COL.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL.C_SEND_TREASURY_NO, "SEND_TREASURY_NO")
   Call cls.SetValue(COL.C_PAY_IN_NO, "PAY_IN_NO")
   Call cls.SetValue(COL.C_REQ_ID, "REQ_ID")


   For i = 0 To RowCount - 1
      pdata(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pdata(COL.C_REC_BUDGET_YEAR) = cls.GetValue(COL.C_REC_BUDGET_YEAR)
      pdata(COL.C_SEND_TREASURY_DATE) = ThaiDate(cls.GetValue(COL.C_SEND_TREASURY_DATE))
      pdata(COL.C_RO_DATE) = ThaiDate(cls.GetValue(COL.C_RO_DATE))
      pdata(COL.C_REVENUE_TYPE_NAME) = cls.GetValue(COL.C_REVENUE_TYPE_NAME)
      pdata(COL.C_SEND_TREASURY_AMT) = Format_Money(cls.GetValue(COL.C_SEND_TREASURY_AMT))
      pdata(COL.C_TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_TREASURY_RCP_DATE))
      pdata(COL.C_RECEIVE_NAME) = cls.GetValue(COL.C_RECEIVE_NAME)
      pdata(COL.C_GF16_NO) = cls.GetValue(COL.C_GF16_NO)
      pdata(COL.C_GF13_NO) = cls.GetValue(COL.C_GF13_NO)
      pdata(COL.C_GF15_NO) = cls.GetValue(COL.C_GF15_NO)
      pdata(COL.C_GF15_CENTER_NO) = cls.GetValue(COL.C_GF15_CENTER_NO)
      pdata(COL.C_GF16_CENTER_NO) = cls.GetValue(COL.C_GF16_CENTER_NO)
      pdata(COL.C_CLOSE_BG_FLAG) = cls.GetValue(COL.C_CLOSE_BG_FLAG)
      pdata(COL.C_SEND_NAME) = cls.GetValue(COL.C_SEND_NAME)
      pdata(COL.C_SEND_TREASURY_ID) = cls.GetValue(COL.C_SEND_TREASURY_ID)
      pdata(COL.C_ORG_ID) = cls.GetValue(COL.C_ORG_ID)
      pdata(COL.C_REVENUE_TYPE_ID) = cls.GetValue(COL.C_REVENUE_TYPE_ID)
      pdata(COL.C_RECEIVE_POS) = cls.GetValue(COL.C_RECEIVE_POS)
      pdata(COL.C_RECEIVE_USER) = cls.GetValue(COL.C_RECEIVE_USER)
      pdata(COL.C_RECEIVE_DATETIME) = ThaiDate(cls.GetValue(COL.C_RECEIVE_DATETIME))
      pdata(COL.C_RECEIVE_UPD_USER) = cls.GetValue(COL.C_RECEIVE_UPD_USER)
      pdata(COL.C_RECEIVE_UPD_DATETIME) = ThaiDate(cls.GetValue(COL.C_RECEIVE_UPD_DATETIME))
      pdata(COL.C_RECEIVE_REMARK) = cls.GetValue(COL.C_RECEIVE_REMARK)
      pdata(COL.C_SEND_ORG) = pdata(COL.C_ORG_NAME)
      pdata(COL.C_ORG_CENTER) = cls.GetValue(COL.C_ORG_CENTER)
      pdata(COL.C_ORG_CODE) = cls.GetValue(COL.C_ORG_CODE)
      pdata(COL.C_SEND_TREASURY_NO) = cls.GetValue(COL.C_SEND_TREASURY_NO)
      pdata(COL.C_PAY_IN_NO) = cls.GetValue(COL.C_PAY_IN_NO)
      pdata(COL.C_REQ_ID) = cls.GetValue(COL.C_REQ_ID)

      mCArray.Add pdata
   Next i

   If mCArray.ItemCount <= 0 Then
      cmdDetail.Visible = False
      cmdSendBack.Visible = False
   Else
      cmdDetail.Visible = True
   End If

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim sSEND_TREASURY_ID As String
   Dim sORG_ID As String
   Dim sTREASURY_RCP_DATE As String
   Dim sRECEIVE_NAME As String
   Dim sRECEIVE_POS As String
   Dim sRECEIVE_REMARK As String
   Dim sGF15_CENTER_NO As String
   Dim sGF16_CENTER_NO As String
   Dim sJOURNAL_DESCRIPTION As String
   Dim sOLD_TREASURY_RCP_DATE  As String
   Dim sRECORD_COUNT As String
   Dim sORG_CENTER As String
   Dim sREQ_ID As String

   Dim i As Long

   SaveData = False

   sSEND_TREASURY_ID = mCArray(grdData.Row, COL.C_SEND_TREASURY_ID)
   sORG_ID = gUser.ORG_ID
   sOLD_TREASURY_RCP_DATE = DateDMY2YMD(mCArray(grdData.Row, COL.C_TREASURY_RCP_DATE))
   sTREASURY_RCP_DATE = DateDMY2YMD(mskDate.Text)
   sRECEIVE_NAME = cboOfficer.Text
   sRECEIVE_POS = Trim$(txtPosition.Text)
   sRECEIVE_REMARK = Trim$(txtDetail.Text)
   sGF15_CENTER_NO = Trim$(txtGF15NO.Text)
   sGF16_CENTER_NO = Trim$(txtGF16NO.Text)
   sORG_CENTER = mCArray(grdData.Row, COL.C_ORG_CENTER)
   sREQ_ID = mCArray(grdData.Row, COL.C_REQ_ID)

'   If mHaveJournal Then
'      sJOURNAL_DESCRIPTION = mClsJournal.GetJournalDesc(1)
'      sRECORD_COUNT = mClsJournal.GetHeaderCount
'   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", sSEND_TREASURY_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", sREQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TREASURY_RCP_DATE", sTREASURY_RCP_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_NAME", sRECEIVE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_POS", sRECEIVE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_REMARK", sRECEIVE_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF15_CENTER_NO", sGF15_CENTER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GF16_CENTER_NO", sGF16_CENTER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_ROW_COUNT", sRECORD_COUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_BUDGET_YEAR", txtRecBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT

   If mHaveJournal Then
      If (iMode = Add) Or (iMode = edit) Then
         If Not mClsJournal.AddVar_InsAcc(pSASD) Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not mClsJournal.AddVar_InsAcc(pSASD) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If iMode = Add Then

      If Not modUtil.CallService(gSaSc, "A2_InsReceiptRv", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not SASDAddVar(gSaSc, pSASD, "OLD_TREASURY_RCP_DATE", sOLD_TREASURY_RCP_DATE) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A2_UpdReceiptRv", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "OLD_TREASURY_RCP_DATE", sOLD_TREASURY_RCP_DATE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "JOURNAL_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A2_DelReceiptRv", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, , , , True) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim eERR As Enum_ErrorType


   ValidateData = False

   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If cbotype.listindex < 0 Then
      MsgBox GetMsg(Missing_Data, lblType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cbotype.Visible And cbotype.Enabled Then cbotype.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Org_FromTo_Ex(mskOrgFrom, txtOrgNameFrom, mskOrgTo, txtOrgNameTo, lblOrgFrom.Caption, "หน่วยงานที่นำส่ง ถึง", False, False, eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskOrgFrom.Visible And mskOrgFrom.Enabled Then mskOrgFrom.SetFocus
      ElseIf eERR = ERR_TYPE_TO Then
         If mskOrgTo.Visible And mskOrgTo.Enabled Then mskOrgTo.SetFocus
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

Private Function ValidateDetailData() As Boolean
On Error GoTo ErrHandle

   Dim cls As clsValidateCboOfficer
   Dim budgetYear As Integer
   Dim recBudgetYear As Integer

   ValidateDetailData = False
   Set cls = New clsValidateCboOfficer

   If Not AccValidate_Date(mskDate.Text, lblReceiptDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_Compare(mskDate.Text, mCArray(grdData.Row, COL.C_SEND_TREASURY_DATE), lblReceiptDate.Caption, "วันที่นำส่งเงิน", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

    txtRecBudgetYear.Text = GetBudgetYear(mskDate.Text)

    If Not AccValidate_BudgetYear(txtRecBudgetYear.Text, lblRecBudgetYear.Caption, True) Then
      mLock.UnlockUI
      If txtRecBudgetYear.Visible And txtRecBudgetYear.Enabled Then
         txtRecBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   budgetYear = CInt(txtYear.Text)
   recBudgetYear = CInt(txtRecBudgetYear.Text)
   If recBudgetYear < budgetYear Then
      MsgBox GetMsg(Invalid_Data, lblRecBudgetYear.Caption, " ต้องไม่น้อยกว่าปีงบประมาณที่นำส่ง"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRecBudgetYear.Visible And txtRecBudgetYear.Enabled Then
         txtRecBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtGF15NO.Text, lblGF15NO.Caption, 10, 10, False) Then
      mLock.UnlockUI
      If txtGF15NO.Visible And txtGF15NO.Enabled Then
         txtGF15NO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtGF16NO.Text, lblGF16NO.Caption, 10, 10, False) Then
      mLock.UnlockUI
      If txtGF16NO.Visible And txtGF16NO.Enabled Then
         txtGF16NO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtGF15NO.Text <> "" And Mid$(txtGF15NO.Text, 1, 2) <> "15" Then
      MsgBox "ข้อมูล" & lblGF15NO.Caption & " ไม่ถูกต้อง " & lblGF15NO.Caption & " ต้องขึ้นต้นด้วย 15 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtGF15NO.Visible And txtGF15NO.Enabled Then
         txtGF15NO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If txtGF16NO.Text <> "" And Mid$(txtGF16NO.Text, 1, 2) <> "16" Then
      MsgBox "ข้อมูล" & lblGF16NO.Caption & " ไม่ถูกต้อง " & lblGF16NO.Caption & " ต้องขึ้นต้นด้วย 16 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtGF16NO.Visible And txtGF15NO.Enabled Then
         txtGF16NO.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If


   If Trim$(cboOfficer.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboOfficer.Visible And cboOfficer.Enabled Then
         cboOfficer.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblPosition.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPosition.Visible And txtPosition.Enabled Then
         txtPosition.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Call cls.AddCombo(cboOfficer)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If

   ValidateDetailData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   If Not grdData.Row > 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If

   txtDivision.Text = mCArray(grdData.Row, COL.C_SEND_ORG)
   txtSendDate.Text = mCArray(grdData.Row, COL.C_SEND_TREASURY_DATE)
   txtRoDate.Text = mCArray(grdData.Row, COL.C_RO_DATE)
   txtType.Text = mCArray(grdData.Row, COL.C_REVENUE_TYPE_NAME)
   txtMoney.Text = mCArray(grdData.Row, COL.C_SEND_TREASURY_AMT)
   txtRecBudgetYear.Text = mCArray(grdData.Row, COL.C_REC_BUDGET_YEAR)
   txtSendName.Text = mCArray(grdData.Row, COL.C_SEND_NAME)
   If mCArray(grdData.Row, COL.C_TREASURY_RCP_DATE) <> "" Then
      mskDate.Text = mCArray(grdData.Row, COL.C_TREASURY_RCP_DATE)
   Else
      mskDate.Text = gConstMskDate
   End If
   txtGF15NO.Text = mCArray(grdData.Row, COL.C_GF15_CENTER_NO)
   txtGF16NO.Text = mCArray(grdData.Row, COL.C_GF16_CENTER_NO)
   cboOfficer.Text = mCArray(grdData.Row, COL.C_RECEIVE_NAME)
   txtPosition.Text = mCArray(grdData.Row, COL.C_RECEIVE_POS)
   txtCreateUser.Text = mCArray(grdData.Row, COL.C_RECEIVE_USER)
   txtCreateDate.Text = mCArray(grdData.Row, COL.C_RECEIVE_DATETIME)
   txtUpdateUser.Text = mCArray(grdData.Row, COL.C_RECEIVE_UPD_USER)
   txtUpdateDate.Text = mCArray(grdData.Row, COL.C_RECEIVE_UPD_DATETIME)
   txtDetail.Text = mCArray(grdData.Row, COL.C_RECEIVE_REMARK)
   txtSendNo.Text = mCArray(grdData.Row, COL.C_SEND_TREASURY_NO)
   txtPayIn.Text = mCArray(grdData.Row, COL.C_PAY_IN_NO)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   cboMonth.TabIndex = Index
   Index = Index + 1
   cbotype.TabIndex = Index
   Index = Index + 1
   txtTypeName.TabIndex = Index
   Index = Index + 1
   cmdType.TabIndex = Index
   Index = Index + 1
   mskOrgFrom.TabIndex = Index
   Index = Index + 1
   cmdOrgFrom.TabIndex = Index
   Index = Index + 1
   txtOrgNameFrom.TabIndex = Index
   Index = Index + 1
   mskOrgTo.TabIndex = Index
   Index = Index + 1
   cmdOrgTo.TabIndex = Index
   Index = Index + 1
   txtOrgNameTo.TabIndex = Index
   Index = Index + 1
   cmdShowData.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtDivision.TabIndex = Index
   Index = Index + 1
   mskDate.TabIndex = Index
   Index = Index + 1
   cmdDate.TabIndex = Index
   Index = Index + 1
   txtSendDate.TabIndex = Index
   Index = Index + 1
   txtRoDate.TabIndex = Index
   Index = Index + 1
   txtGF15NO.TabIndex = Index
   Index = Index + 1
   txtGF16NO.TabIndex = Index
   Index = Index + 1
   txtType.TabIndex = Index
   Index = Index + 1
   cboOfficer.TabIndex = Index
   Index = Index + 1
   txtMoney.TabIndex = Index
   Index = Index + 1
   txtRecBudgetYear.TabIndex = Index
   Index = Index + 1
   txtPosition.TabIndex = Index
   Index = Index + 1
   txtSendName.TabIndex = Index
   Index = Index + 1
   txtDetail.TabIndex = Index
   Index = Index + 1
   cmdSaveReceive.TabIndex = Index
   Index = Index + 1
   cmdSendBack.TabIndex = Index
   Index = Index + 1
   cmdCancelReceive.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabStop()
On Error GoTo ErrHandle

   txtTypeName.Enabled = False
   txtTypeName.TabStop = False

   txtOrgNameFrom.Enabled = False
   txtOrgNameFrom.TabStop = False

   txtOrgNameTo.Enabled = False
   txtOrgNameTo.TabStop = False

   txtDivision.Enabled = False
   txtDivision.TabStop = False

   txtSendDate.Enabled = False
   txtSendDate.TabStop = False

   txtRoDate.Enabled = False
   txtRoDate.TabStop = False

   txtType.Enabled = False
   txtType.TabStop = False

   txtMoney.Enabled = False
   txtMoney.TabStop = False

   txtRecBudgetYear.Enabled = False
   txtRecBudgetYear.TabStop = False

   txtSendName.Enabled = False
   txtSendName.TabStop = False

   txtCreateUser.Enabled = False
   txtCreateUser.TabStop = False

   txtCreateDate.Enabled = False
   txtCreateDate.TabStop = False

   txtUpdateUser.Enabled = False
   txtUpdateUser.TabStop = False

   txtUpdateDate.Enabled = False
   txtUpdateDate.TabStop = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabStop")
   err.Raise gErrhandler.LastErrNo, "SetTabStop", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = gUser.Default_Budget_Year
   cboMonth.listindex = 0
   cbotype.listindex = 1
   txtTypeName.Text = ""
   txtTypeName.tag = ""
   mskOrgFrom.Text = gConstOrgFormat
   mskOrgFrom.tag = ""
   txtOrgNameFrom.Text = ""

   mskOrgTo.Text = gConstOrgFormat
   mskOrgTo.tag = ""
   txtOrgNameTo.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub clearDetail()
On Error GoTo ErrHandle

   txtDivision.Text = ""
   txtSendDate.Text = ""
   txtRoDate.Text = ""
   txtType.Text = ""
   txtMoney.Text = ""
   txtRecBudgetYear.Text = ""
   txtSendName.Text = ""
   mskDate.Text = gConstMskDate
   txtGF15NO.Text = ""
   txtGF16NO.Text = ""
   cboOfficer.Text = ""
   txtPosition.Text = ""
   txtDetail.Text = ""
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   txtSendNo.Text = ""
   txtPayIn.Text = ""

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
'      cmdDetail.Visible = True
'   Else
'      cmdDetail.Visible = False
   End If

   cmdDetail.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Function LookUpAccJournal() As Boolean
On Error GoTo ErrHandle

   Dim strBudgetYear As String
   Dim strOrgID As String
   Dim strJournalDate As String
   Dim strJournalDesc As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strRevenueTypeID As String
   Dim strMapAccCode As String
   Dim pSASD As Long

   LookUpAccJournal = False
   mHaveJournal = True

   strBudgetYear = Trim$(txtRecBudgetYear.Text)
   strOrgID = gUser.ORG_ID
   strJournalDate = DateDMY2YMD(mskDate.Text)
   If cbotype.listindex = 0 Then
      strJournalDesc = "ยกเลิกรับเงินรายได้ " & mCArray(grdData.Row, COL.C_REVENUE_TYPE_NAME) & " ที่หน่วยงาน " _
                    & mCArray(grdData.Row, COL.C_ORG_CODE) & " นำส่ง"
   Else
      strJournalDesc = "บันทึกรับเงินรายได้ " & mCArray(grdData.Row, COL.C_REVENUE_TYPE_NAME) & " ที่หน่วยงาน " & mCArray(grdData.Row, COL.C_ORG_CODE) & " นำส่ง"
   End If

   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize(A2_LstReceiptRvJR)

   Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, EF_TYPE)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If iMode = Add Or iMode = edit Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mCArray(grdData.Row, COL.C_REVENUE_TYPE_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", mCArray(grdData.Row, COL.C_SEND_TREASURY_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mCArray(grdData.Row, COL.C_REQ_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_AMT", Unformat_Money(Trim$(txtMoney.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_ORG_ID", mCArray(grdData.Row, COL.C_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtRecBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TREASURY_RCP_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", mCArray(grdData.Row, COL.C_ORG_CENTER)) Then GoTo BEFORE_EXIT

   If Not mClsJournal.AddVar_A2_LstReceiptJR(pSASD) Then GoTo BEFORE_EXIT

   If Not mClsJournal.ShowLookUpAccJR Then
      If mCArray(grdData.Row, COL.C_ORG_CENTER) = "Y" Then
         If mClsJournal.isCanceled Then
            mHaveJournal = True
         Else
            mHaveJournal = False
         End If
      End If
      GoTo BEFORE_EXIT
   End If

   LookUpAccJournal = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   '---------------- CONMAND ----------------
   Select Case mode
      Case Initial
         cmdShowData.Visible = True
         cmdShowData.Enabled = cBoolTag(cmdShowData.tag)
         cmdClear.Visible = True
         cmdClear.Enabled = True
         cmdSaveReceive.Visible = False
         cmdSaveReceive.Enabled = False
         cmdSendBack.Visible = False
         cmdSendBack.Enabled = False
         cmdCancelReceive.Visible = False
         cmdCancelReceive.Enabled = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False
      Case Add
         cmdShowData.Visible = True
         cmdShowData.Enabled = False
         cmdClear.Visible = True
         cmdClear.Enabled = False
         cmdSaveReceive.Visible = True
         cmdSaveReceive.Enabled = False
         cmdSendBack.Visible = True
         cmdSendBack.Enabled = False
         cmdCancelReceive.Visible = False
         cmdCancelReceive.Enabled = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False

      Case Except
         cmdShowData.Visible = True
         cmdShowData.Enabled = False
         cmdClear.Visible = True
         cmdClear.Enabled = False
         cmdSaveReceive.Visible = False
         cmdSaveReceive.Enabled = False
         cmdSendBack.Visible = False
         cmdSendBack.Enabled = False
         cmdCancelReceive.Visible = True
         cmdCancelReceive.Enabled = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False

      Case edit
         cmdShowData.Visible = True
         cmdShowData.Enabled = False
         cmdClear.Visible = True
         cmdClear.Enabled = False
         cmdSaveReceive.Visible = False
         cmdSaveReceive.Enabled = False
         cmdSendBack.Visible = False
         cmdSendBack.Enabled = False
         cmdCancelReceive.Visible = False
         cmdCancelReceive.Enabled = False
         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False

      Case Ready
         cmdShowData.Visible = True
         cmdShowData.Enabled = cBoolTag(cmdShowData.tag)
         cmdClear.Visible = True
         cmdClear.Enabled = True
         Select Case cbotype.listindex
            Case 0
               cmdSaveReceive.Visible = False
               cmdSaveReceive.Enabled = False
               cmdSendBack.Visible = False
               cmdSendBack.Enabled = False
               cmdCancelReceive.Visible = True
               cmdCancelReceive.Enabled = cBoolTag(cmdCancelReceive.tag)
               cmdDetailAccount.Visible = True
               cmdDetailAccount.Enabled = True
            Case 1
               cmdSaveReceive.Visible = True
               cmdSaveReceive.Enabled = cBoolTag(cmdSaveReceive.tag)
               cmdSendBack.Visible = True
               cmdSendBack.Enabled = cBoolTag(cmdSaveReceive.tag)
               cmdCancelReceive.Visible = False
               cmdCancelReceive.Enabled = False
               cmdEdit.Visible = False
               cmdEdit.Enabled = False
               cmdDetailAccount.Visible = False
               cmdDetailAccount.Enabled = False
         End Select
   End Select

   '---------------- CONTROL ----------------

   Select Case mode
      Case Initial, Ready
         txtYear.Locked = False
         cmdType.Enabled = True
         txtGF15NO.Locked = True
         txtGF16NO.Locked = True
         txtPosition.Locked = True
         txtDetail.Locked = True
         txtRecBudgetYear.Enabled = False
         lblRecBudgetYear.ForeColor = &H80000012
         cboMonth.Enabled = True
         cbotype.Enabled = True
         cboOfficer.Enabled = False
         mskOrgFrom.Enabled = True
         cmdOrgFrom.Enabled = True
         mskOrgTo.Enabled = True
         cmdOrgTo.Enabled = True
         mskDate.Enabled = False
         cmdDate.Enabled = False
         grdData.Enabled = True

      Case Add, edit, Except
         txtYear.Locked = True
         cmdType.Enabled = False
         txtGF15NO.Locked = False
         txtGF16NO.Locked = False
         txtPosition.Locked = False
         txtDetail.Locked = False
         txtRecBudgetYear.Enabled = False
         lblRecBudgetYear.ForeColor = &H80000012
         cboMonth.Enabled = False
         cbotype.Enabled = False
         cboOfficer.Enabled = True
         mskOrgFrom.Enabled = False
         cmdOrgFrom.Enabled = False
         mskOrgTo.Enabled = False
         cmdOrgTo.Enabled = False
         mskDate.Enabled = True
         cmdDate.Enabled = True
         grdData.Enabled = False

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานที่นำส่ง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่นำส่ง", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำส่งเงิน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ RO", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายรับที่นำส่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารการนำส่งเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบ Pay in", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้ากระทรวงการคลัง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ตรวจรับ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF13", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF16", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15 (ภูมิภาค)", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15 (ส่วนกลาง)", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF16 (ส่วนกลาง)", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "close_budget_flag", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 15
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

Private Sub cboMonth_Click()
On Error GoTo ErrHandle

   iMode = Initial
   Call clearDetail

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficer_Change()
On Error GoTo ErrHandle
   txtPosition.Text = cboOfficer.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOfficer_Click()
On Error GoTo ErrHandle

   txtPosition.Text = cboOfficer.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   iMode = Initial
   Call clearDetail

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   iMode = Ready

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetFocusGrid

   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelReceive_Click()
On Error GoTo ErrHandle

   Dim retCode As Long

   iMode = Except

   If MsgBox("ต้องการยกเลิกการรับเงินรายได้หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   mHaveJournal = False

   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If

   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
         MsgBox "ยกเลิกการรับเงินรายได้เรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
         iMode = Initial
         mLock.UnlockUI
         Call clearDetail
         If txtYear.Visible And txtYear.Enabled Then
            txtYear.SetFocus
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      iMode = Ready
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   End If

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelReceive_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   iMode = Initial

   Call ClearCondition
   Call clearDetail

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   If mBudgetYear <> "" Then txtYear.Text = mBudgetYear
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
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

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS201d
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS201d
   frm.SendTreasuryId = mCArray(grdData.Row, COL.C_SEND_TREASURY_ID)
   frm.OrgId = mCArray(grdData.Row, COL.C_ORG_ID)
   frm.budgetYear = Trim(txtYear.Text)
   Load frm
   frm.Show vbModal

'   If Not frm.P_SELECT_CANCEL Then
'      m_DEBTOR_ID = frm.P_DEBTOR_ID
'      If Not GetData Then
'         m_DEBTOR_ID = ""
'         Call SetLocalMode(Initial)
'         GoTo BEFORE_EXIT
'      Else
'         Call SetLocalMode(Ready)
'      End If
'   End If

   Unload frm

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

   If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
      frm2.P_ORG_ID = gUser.ORG_ID
      frm2.P_ORG_CENTER = gUser.ORG_CENTER
      frm2.P_DOC_TYPE = "A208"
      If mCArray(grdData.Row, COL.C_SEND_TREASURY_ID) <> "" Then
         frm2.P_DOC_ID = mCArray(grdData.Row, COL.C_SEND_TREASURY_ID)
      Else
         frm2.P_DOC_ID = mCArray(grdData.Row, COL.C_REQ_ID)
      End If
      frm2.P_SERVICE_OPTION = frm.serviceOption
      frm2.P_APP_CODE = "A2"
      Load frm2
      Call Openform_Child(frm2, frmMain.hwnd, True)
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   If mskDate.Visible And mskDate.Enabled Then
      mskDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgFrom_Click()
On Error GoTo ErrHandle
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   Call OnCmdOrgClick(mskOrgFrom, txtOrgNameFrom, cls)
   mskOrgFrom.tag = cls.ORG_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgTo_Click()
On Error GoTo ErrHandle
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg
   Call OnCmdOrgClick(mskOrgTo, txtOrgNameTo, cls)
   mskOrgTo.tag = cls.ORG_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   Dim retCode As Long
   Dim sMsg As String
   Dim sTmp As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = edit Then
      sTmp = mCArray(grdData.Row, COL.C_SEND_TREASURY_ID)
   End If

   If Not ValidateDetailData Then
      GoTo BEFORE_EXIT
   End If

   If mskDate.Text <> txtRoDate.Text Then
      If MsgBox("วันที่เงินเข้ากระทรวงการคลังที่ระบุ ไม่ตรงกับวันที่ RO ต้องการบันทึกข้อมูลใช่หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         If mskDate.Visible And mskDate.Enabled Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If Not LookUpAccJournal Then
      If mHaveJournal Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If

   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
         MsgBox "บันทึกข้อมูลเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
         iMode = Initial
         mLock.UnlockUI
         Call clearDetail
         If txtYear.Visible And txtYear.Enabled Then
            txtYear.SetFocus
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      iMode = Ready
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   End If

   grdData.Row = mCArray.FindPattern(COL.C_SEND_TREASURY_ID, sTmp)

   Call SetMode(Me, iMode)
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

Private Sub cmdSaveReceive_Click()
On Error GoTo ErrHandle

   iMode = Add

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   If mskDate.Visible And mskDate.Enabled Then
      mskDate.SetFocus
   End If

'   If (mCArray(grdData.row, COL.C_REVENUE_TYPE_ID) = "1") Or (mCArray(grdData.row, COL.C_REVENUE_TYPE_ID) = "2") Then
'      If mCArray(grdData.row, COL.C_CLOSE_BG_FLAG) = "Y" Then
'        txtRecBudgetYear.Enabled = False
'        lblRecBudgetYear.ForeColor = &H80000012
'      Else
'        txtRecBudgetYear.Enabled = True
'        lblRecBudgetYear.ForeColor = &HFF0000
'      End If
'   Else
'      txtRecBudgetYear.Enabled = False
'      lblRecBudgetYear.ForeColor = &H80000012
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveReceive_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSendBack_Click()
On Error GoTo ErrHandle

   Dim retCode As Long
   Dim sendID As String
   Dim frm As frmACCS201_1
   Set frm = New frmACCS201_1
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Except
   sendID = mCArray(grdData.Row, COL.C_SEND_TREASURY_ID)
   frm.P_SEND_TREASURY_ID = sendID
   frm.P_BUDGET_YEAR = txtYear.Text
   frm.P_SEND_TREASURY_NO = mCArray(grdData.Row, COL.C_SEND_TREASURY_NO)
   frm.P_RETURN_DATE = ThaiDate(gCurrentDate)
   frm.P_ENABLE = True

   Load frm
   frm.Show vbModal

   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
         MsgBox "ส่งกลับข้อมูลเรียบร้อยแล้ว", vbInformation, MSG_TITLE_INFORMATION
         iMode = Initial
         mLock.UnlockUI
         Call clearDetail
         If txtYear.Visible And txtYear.Enabled Then
            txtYear.SetFocus
         End If
         Call SetMode(Me, iMode)
         Call SetLocalMode(iMode)
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      grdData.Row = mCArray.FindPattern(COL.C_SEND_TREASURY_ID, sendID)
      GoTo BEFORE_EXIT
   End If

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendBack_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdShowData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not LoadData Then
      iMode = Initial
      mLock.UnlockUI
      Call clearDetail
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   End If

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   If mCArray(grdData.Row, COL.C_ORG_CENTER) = "N" Then
      cmdSendBack.Visible = True
   Else
      cmdSendBack.Visible = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdType_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS224d
   Set frm = New frmACCS224d
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   frm.pSendFlag = "Y"
   frm.pServiceOption = "3"
   frm.pBudgetYear = txtYear.Text

   Load frm
   frm.Show vbModal
   If frm.Cancel Then
      GoTo BEFORE_EXIT
   End If

   txtTypeName.Text = frm.pDocTypeName
   txtTypeName.tag = frm.pRevenueTypeId

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================ Event ================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID

   cmdSaveReceive.tag = "APPROVE"
   cmdSendBack.tag = "SEND_BACK"
   cmdShowData.tag = "SEARCH"
   cmdEdit.tag = "EDIT"
   cmdCancelReceive.tag = "CANCEL"

   Call InitForm_Style(Me, True, True)

   Call initGrid
   Call LoadComboBudgetMonth(cboMonth)
   Call cboMonth.AddItem("", 0)
   cbotype.Clear
   Call cbotype.AddItem("บันทึกรับเงินแล้ว")
   Call cbotype.AddItem("ยังไม่บันทึกรับเงิน")
   cbotype.listindex = 1
   Call SetTabIndex
   Call SetTabStop

   txtGF15NO.InputStyle = eNumberOnly
   txtGF16NO.InputStyle = eNumberOnly
'   Call SetSmartTextBoxProperty(txtGF15NO, 0, , eNumberOnly, 10)

   cboOfficer.Clone = gCboOfficer
   cboOfficer.LockLevel = cbsOffice

   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   txtYear.Text = gUser.Default_Budget_Year
   mskOrgFrom.Text = gConstOrgFormat
   mskOrgFrom.tag = ""
   txtOrgNameFrom.Text = ""

   mskOrgTo.Text = gConstOrgFormat
   mskOrgTo.tag = ""
   txtOrgNameTo.Text = ""

   If bFromS251 Then
      txtYear.Text = mBudgetYear
      mskOrgFrom.Text = Format_Org(mOrgCode)
      Call ValidateData
      Call LoadData
      iMode = Ready
   Else
      iMode = Initial
   End If

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   cmdDetail.Visible = False

   SendKeys "{TAB}"

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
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

'============================== Button ==============================

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)

   If Trim$(mskDate.Text) <> gConstMskDate Then
      txtRecBudgetYear.Text = GetBudgetYear(mskDate.Text)
   End If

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   cmdExit.Enabled = False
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmACCS201 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   If Not grdData.Row > 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If

   txtDivision.Text = mCArray(grdData.Row, COL.C_SEND_ORG)
   txtSendDate.Text = mCArray(grdData.Row, COL.C_SEND_TREASURY_DATE)
   txtRoDate.Text = mCArray(grdData.Row, COL.C_RO_DATE)
   txtType.Text = mCArray(grdData.Row, COL.C_REVENUE_TYPE_NAME)
   txtMoney.Text = mCArray(grdData.Row, COL.C_SEND_TREASURY_AMT)
   txtRecBudgetYear.Text = mCArray(grdData.Row, COL.C_REC_BUDGET_YEAR)
   txtSendName.Text = mCArray(grdData.Row, COL.C_SEND_NAME)
   If mCArray(grdData.Row, COL.C_TREASURY_RCP_DATE) <> "" Then
      mskDate.Text = mCArray(grdData.Row, COL.C_TREASURY_RCP_DATE)
   Else
      mskDate.Text = gConstMskDate
   End If
   txtGF15NO.Text = mCArray(grdData.Row, COL.C_GF15_CENTER_NO)
   txtGF16NO.Text = mCArray(grdData.Row, COL.C_GF16_CENTER_NO)
   cboOfficer.Text = mCArray(grdData.Row, COL.C_RECEIVE_NAME)
   txtPosition.Text = mCArray(grdData.Row, COL.C_RECEIVE_POS)
   txtCreateUser.Text = mCArray(grdData.Row, COL.C_RECEIVE_USER)
   txtCreateDate.Text = mCArray(grdData.Row, COL.C_RECEIVE_DATETIME)
   txtUpdateUser.Text = mCArray(grdData.Row, COL.C_RECEIVE_UPD_USER)
   txtUpdateDate.Text = mCArray(grdData.Row, COL.C_RECEIVE_UPD_DATETIME)
   txtDetail.Text = mCArray(grdData.Row, COL.C_RECEIVE_REMARK)
   txtSendNo.Text = mCArray(grdData.Row, COL.C_SEND_TREASURY_NO)
   txtPayIn.Text = mCArray(grdData.Row, COL.C_PAY_IN_NO)

   If mCArray(grdData.Row, COL.C_REVENUE_TYPE_ID) = 1 Or mCArray(grdData.Row, COL.C_REVENUE_TYPE_ID) = 2 Then
      cmdDetail.Visible = True
   Else
      cmdDetail.Visible = False
   End If

   If mCArray(grdData.Row, COL.C_ORG_CENTER) = "N" Then
      If mCArray(grdData.Row, COL.C_REQ_ID) = "" Then
         cmdSendBack.Visible = True
      Else
         cmdSendBack.Visible = False
      End If
      lblRecBudgetYear.Visible = True
      txtRecBudgetYear.Visible = True
   Else
      cmdSendBack.Visible = False
      lblRecBudgetYear.Visible = False
      txtRecBudgetYear.Visible = False
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle

    If Trim$(mskDate.Text) <> gConstMskDate Then
      txtRecBudgetYear.Text = GetBudgetYear(mskDate.Text)
    Else
      txtRecBudgetYear.Text = ""
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgFrom_Change()
On Error GoTo ErrHandle

   iMode = Initial
   txtOrgNameFrom.Text = ""
   mskOrgFrom.tag = ""
   Call clearDetail

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgFrom_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgFrom)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, mskOrgFrom) Then GoTo BEFORE_EXIT

   mskOrgFrom.Text = cls.org_fullcode
   txtOrgNameFrom.Text = cls.org_name
   mskOrgFrom.tag = cls.ORG_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgTo_Change()
On Error GoTo ErrHandle

   iMode = Initial
   txtOrgNameTo.Text = ""
   mskOrgTo.tag = ""
   Call clearDetail

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, mskOrgTo) Then GoTo BEFORE_EXIT

   mskOrgTo.Text = cls.org_fullcode
   txtOrgNameTo.Text = cls.org_name
   mskOrgTo.tag = cls.ORG_ID


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgTo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDetail_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDetail)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDetail_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtGF15NO_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtGF15NO)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtGF15NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtGF16NO_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtGF16NO)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtGF16NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPosition_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPosition)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeName_Change()
On Error GoTo ErrHandle
   iMode = Initial
   Call clearDetail
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   iMode = Initial
   Call clearDetail

   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
