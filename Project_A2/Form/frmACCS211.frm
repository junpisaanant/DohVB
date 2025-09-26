VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS211 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8295
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8295
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdReply 
      Caption         =   "แก้ไขการบันทึกตอบรับ"
      Height          =   375
      Left            =   5280
      TabIndex        =   87
      Top             =   6720
      Width           =   1785
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9090
      TabIndex        =   64
      Top             =   6720
      Width           =   1275
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3960
      TabIndex        =   37
      Top             =   6720
      Width           =   1275
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2640
      TabIndex        =   2
      Top             =   6720
      Width           =   1275
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1320
      TabIndex        =   1
      Top             =   6720
      Width           =   1275
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6720
      Width           =   1275
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10440
      TabIndex        =   3
      Top             =   6720
      Width           =   1275
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6740
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   11715
      Begin VB.Frame FrameTab 
         BackColor       =   &H00C0E0FF&
         Height          =   4275
         Index           =   0
         Left            =   120
         TabIndex        =   14
         Top             =   2220
         Width           =   11535
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   4440
            Style           =   2  'Dropdown List
            TabIndex        =   67
            Top             =   210
            Width           =   1980
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายละเอียดเอกสารอ้างอิง"
            Height          =   2835
            Left            =   120
            TabIndex        =   16
            Top             =   1320
            Width           =   11355
            Begin VB.CommandButton cmdDelDetail 
               Caption         =   "ลบรายการ"
               Height          =   375
               Left            =   1650
               TabIndex        =   39
               Top             =   2370
               Width           =   1395
            End
            Begin VB.CommandButton cmdAddDetail 
               Caption         =   "เพิ่มรายการ"
               Height          =   375
               Left            =   210
               TabIndex        =   38
               Top             =   2370
               Width           =   1395
            End
            Begin GridEX20.GridEX grdData 
               Height          =   2025
               Left            =   240
               TabIndex        =   17
               Top             =   300
               Width           =   10860
               _ExtentX        =   19156
               _ExtentY        =   3572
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
               FormatStyle(1)  =   "frmACCS211.frx":0000
               FormatStyle(2)  =   "frmACCS211.frx":015C
               FormatStyle(3)  =   "frmACCS211.frx":020C
               FormatStyle(4)  =   "frmACCS211.frx":02C0
               FormatStyle(5)  =   "frmACCS211.frx":0398
               FormatStyle(6)  =   "frmACCS211.frx":0450
               FormatStyle(7)  =   "frmACCS211.frx":0530
               ImageCount      =   0
               PrinterProperties=   "frmACCS211.frx":0550
            End
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   330
            Left            =   7140
            TabIndex        =   15
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   7530
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   210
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
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   6420
            TabIndex        =   19
            Tag             =   "777"
            Top             =   210
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtRenterAddr 
            Height          =   645
            Left            =   1830
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   600
            Width           =   6510
            _ExtentX        =   11483
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRenterTel 
            Height          =   315
            Left            =   9225
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   600
            Width           =   1665
            _ExtentX        =   2937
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
         Begin EMS.SmartTextBox txtRenterFax 
            Height          =   315
            Left            =   9225
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   960
            Width           =   1665
            _ExtentX        =   2937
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1950
            TabIndex        =   69
            Top             =   210
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999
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
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   68
            Top             =   240
            Width           =   1740
         End
         Begin VB.Label lblFax_2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   8640
            TabIndex        =   26
            Top             =   1020
            Width           =   525
         End
         Begin VB.Label lblTel_2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรศัพท์"
            Height          =   195
            Left            =   8550
            TabIndex        =   25
            Top             =   660
            Width           =   615
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "แจ้งเตือนไปยังผู้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2910
            TabIndex        =   24
            Top             =   270
            Width           =   1410
         End
         Begin VB.Label lblAddress_2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่ผู้เช่า"
            Height          =   195
            Left            =   1080
            TabIndex        =   23
            Top             =   600
            Width           =   660
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00FFC0FF&
         Height          =   3015
         Index           =   2
         Left            =   0
         TabIndex        =   75
         Top             =   3330
         Width           =   11400
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   8655
            Style           =   1  'Graphical
            TabIndex        =   85
            TabStop         =   0   'False
            Top             =   240
            Width           =   375
         End
         Begin EMS.SmartTextBox txtReplyDocNo 
            Height          =   315
            Left            =   1785
            TabIndex        =   76
            Top             =   240
            Width           =   3480
            _ExtentX        =   6138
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
         Begin EMS.SmartTextBox txtReplyReason 
            Height          =   630
            Left            =   1785
            TabIndex        =   77
            Top             =   630
            Width           =   9240
            _ExtentX        =   16298
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtReplyPos 
            Height          =   315
            Left            =   1785
            TabIndex        =   78
            Top             =   1725
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.ComboSelect cboReplyName 
            Height          =   315
            Left            =   1785
            TabIndex        =   79
            Top             =   1320
            Width           =   3510
            _ExtentX        =   6191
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
            RoleName        =   "ชื่อผู้ลงนาม"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   7515
            TabIndex        =   86
            Top             =   240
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
         Begin VB.Label lblReplyPos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้บันทึกตอบรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   75
            TabIndex        =   84
            Top             =   1725
            Width           =   1635
         End
         Begin VB.Label lblReplyName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึกตอบรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   83
            Top             =   1320
            Width           =   1230
         End
         Begin VB.Label lblReplyDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่หนังสือตอบรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6150
            TabIndex        =   82
            Top             =   240
            Width           =   1290
         End
         Begin VB.Label lblReplyReason 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลการค้างชำระ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   360
            TabIndex        =   81
            Top             =   630
            Width           =   1350
         End
         Begin VB.Label lblReplyDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสือตอบรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   375
            TabIndex        =   80
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   320
         Left            =   7680
         TabIndex        =   72
         Top             =   600
         Width           =   375
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00C0C0FF&
         Height          =   3015
         Index           =   1
         Left            =   180
         TabIndex        =   47
         Top             =   2310
         Width           =   11400
         Begin EMS.SmartTextBox txtRecPos 
            Height          =   315
            Left            =   1545
            TabIndex        =   48
            Top             =   630
            Width           =   3390
            _ExtentX        =   5980
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtExaminerPos 
            Height          =   315
            Left            =   1545
            TabIndex        =   49
            Top             =   1350
            Width           =   3390
            _ExtentX        =   5980
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtSignatoryPos3 
            Height          =   315
            Left            =   7530
            TabIndex        =   50
            Top             =   1350
            Width           =   3510
            _ExtentX        =   6191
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
         Begin EMS.SmartTextBox txtSignatoryPos1 
            Height          =   315
            Left            =   7530
            TabIndex        =   51
            Top             =   630
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtSignatoryPos2 
            Height          =   315
            Left            =   7530
            TabIndex        =   52
            Top             =   990
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.ComboSelect cboExaminerName 
            Height          =   315
            Left            =   1545
            TabIndex        =   53
            Top             =   990
            Width           =   3390
            _ExtentX        =   5980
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
            RoleName        =   "ชื่อผู้ตรวจสอบ"
         End
         Begin EMS.ComboSelect cboRecName 
            Height          =   315
            Left            =   1545
            TabIndex        =   54
            Top             =   270
            Width           =   3390
            _ExtentX        =   5980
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
            RoleName        =   "ชื่อผู้บันทึก"
         End
         Begin EMS.ComboSelect cboSignatoryName 
            Height          =   315
            Left            =   7530
            TabIndex        =   55
            Top             =   270
            Width           =   3510
            _ExtentX        =   6191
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
            RoleName        =   "ชื่อผู้ลงนาม"
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   63
            Top             =   270
            Width           =   735
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   330
            TabIndex        =   62
            Top             =   630
            Width           =   1140
         End
         Begin VB.Label lblAuditPosition 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   105
            TabIndex        =   61
            Top             =   1380
            Width           =   1365
         End
         Begin VB.Label lblAuditUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   60
            Top             =   990
            Width           =   960
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 3"
            Height          =   195
            Left            =   6225
            TabIndex        =   59
            Top             =   1380
            Width           =   1230
         End
         Begin VB.Label lblSaveUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ลงนาม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6675
            TabIndex        =   58
            Top             =   270
            Width           =   765
         End
         Begin VB.Label lblSavePosition1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6225
            TabIndex        =   57
            Top             =   630
            Width           =   1215
         End
         Begin VB.Label lblSavePosition2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 2"
            Height          =   195
            Left            =   6225
            TabIndex        =   56
            Top             =   990
            Width           =   1230
         End
      End
      Begin VB.CommandButton cmdPurInvNo 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   330
         Left            =   3180
         TabIndex        =   66
         Top             =   232
         Width           =   375
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   60
         TabIndex        =   46
         Top             =   1530
         Width           =   10680
         _ExtentX        =   18838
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5535
         Style           =   1  'Graphical
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   247
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   10665
         Style           =   1  'Graphical
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   247
         Width           =   375
      End
      Begin EMS.SmartTextBox txtAddress 
         Height          =   495
         Left            =   1440
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   960
         Width           =   4470
         _ExtentX        =   7885
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtPurInvNo 
         Height          =   315
         Left            =   1440
         TabIndex        =   29
         Top             =   240
         Width           =   1695
         _ExtentX        =   2990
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2160
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   600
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   440
         Left            =   120
         TabIndex        =   5
         Top             =   6200
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   120
            Width           =   1900
            _ExtentX        =   3360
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
            TabIndex        =   11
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
            TabIndex        =   12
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
            TabIndex        =   13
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
            Left            =   5700
            TabIndex        =   9
            Top             =   150
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8550
            TabIndex        =   8
            Top             =   135
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2790
            TabIndex        =   7
            Top             =   135
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   90
            TabIndex        =   6
            Top             =   135
            Width           =   435
         End
      End
      Begin EMS.SmartTextBox txtDocDate 
         Height          =   315
         Left            =   10365
         TabIndex        =   40
         TabStop         =   0   'False
         Top             =   960
         Width           =   1125
         _ExtentX        =   1984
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
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   6960
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   960
         Width           =   2265
         _ExtentX        =   3995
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   9510
         TabIndex        =   42
         Top             =   247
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
         Index           =   0
         Left            =   4410
         TabIndex        =   44
         Top             =   247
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1440
         TabIndex        =   70
         TabStop         =   0   'False
         Top             =   600
         Width           =   690
         _ExtentX        =   1217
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   6960
         TabIndex        =   73
         Top             =   600
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRentOrgName 
         Height          =   315
         Left            =   8070
         TabIndex        =   74
         TabStop         =   0   'False
         Top             =   600
         Width           =   3420
         _ExtentX        =   6033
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
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   11100
         TabIndex        =   88
         Top             =   1530
         Width           =   465
      End
      Begin VB.Label Label2 
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ให้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6300
         TabIndex        =   71
         Top             =   660
         Width           =   555
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ตรวจสอบรายงานเงินฝากกระทรวงการคลัง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6180
         TabIndex        =   45
         Top             =   300
         Width           =   3240
      End
      Begin VB.Label lblDocDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3855
         TabIndex        =   36
         Top             =   300
         Width           =   480
      End
      Begin VB.Label lblDocNo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   450
         TabIndex        =   35
         Top             =   300
         Width           =   885
      End
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานผู้บันทึก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   34
         Top             =   660
         Width           =   1230
      End
      Begin VB.Label lblAddress 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ที่อยู่ผู้บันทึก"
         Height          =   195
         Left            =   495
         TabIndex        =   33
         Top             =   960
         Width           =   840
      End
      Begin VB.Label lblTel 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสือ"
         Height          =   195
         Left            =   6015
         TabIndex        =   32
         Top             =   1020
         Width           =   840
      End
      Begin VB.Label lblFax 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่หนังสือ"
         Height          =   195
         Left            =   9435
         TabIndex        =   31
         Top             =   1020
         Width           =   795
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10440
      TabIndex        =   65
      Top             =   6720
      Width           =   1275
   End
End
Attribute VB_Name = "frmACCS211"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS211"
Private Const SCREEN_ID = "ACCS211"
Private Const TITLE_NAME = "การบันทึกใบแจ้งเตือนการค้างชำระค่าเช่า"

Private Const MENU_NAME_0 = "รายละเอียดการแจ้งเตือน"
Private Const MENU_NAME_1 = "ผู้ลงนาม"
Private Const MENU_NAME_2 = "รายละเอียดการตอบรับ"

Private Const CDATE_PUR_INV_DATE = 0
Private Const CDATE_BS_CHECK_DATE = 1
Private Const CDATE_REPLY_DATE = 2

Private Const EDIT_FLAG = "1"
Private Const REPLY_FLAG = "2"

Private Const STEP_FLAG_M_DESC As String = "สถานะ: จัดทำเอกสาร"
Private Const STEP_FLAG_A_DESC As String = "สถานะ: ออกเลขแล้ว"
Private Const STEP_FLAG_RE_DESC As String = "สถานะ: ตอบรับแล้ว"

Private Const REPLY_CMD_NAME As String = "บันทึกตอบรับ"
Private Const EDIT_REPLY_CMD_NAME As String = "แก้ไขการบันทึกตอบรับ"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private mArrayPrint As CgrdArray
Private bFromS215 As Boolean
Private sInvNO As String
Private mUpdFlag As String
Private mStepFlag As String

Private Enum COL
   seq
   RENT_YEAR_MONTH
   REF_DOC_NO
   doc_no
   doc_date
   DUE_DATE
   inv_amt
   SEND_AMT
   W_REMAIN_AMT
   C_REMAIN_AMT
   V_REMAIN_AMT
   O_REMAIN_AMT
   S_REMAIN_AMT
   VAT_REMAIN_AMT
   TOT_REMAIN_AMT
   REF_DOC_TYPE
   REF_DOC_ID
   count
End Enum

Private bFromS251 As Boolean
Private mBudgetYear As String
Private mRefDonNo As String
Private bFromM201 As Boolean

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property
Public Property Let pRefDocNo(sVal As String)
   mRefDonNo = sVal
End Property
Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property
Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property
Public Property Let pInvNo(val As String)
   sInvNO = val
End Property
Public Property Let pFromS215(val As Boolean)
   bFromS215 = val
End Property


Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   Dim iX As Integer
   
   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)

   End With
   stbMainMenu.Left = 75
   
   stbMainMenu.ZOrder (1)
   
   For iX = 0 To FrameTab.count - 1
      FrameTab(iX).Visible = False
      FrameTab(iX).Left = stbMainMenu.Left
      FrameTab(iX).Top = 1910
      FrameTab(iX).Width = 11535
      FrameTab(iX).Height = 4275
      
      
      FrameTab(iX).BackColor = &HE8EFE0
   Next
   stbMainMenu.ShowMenu
   Call stbMainMenu.Click_Tab(0)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid(Optional bHaveVat As Boolean = True)
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition
Set mCGridEx = New CGridEX
'Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน/ปี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างถึงบันทึกที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ครบกำหนดชำระ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงค้าง รหัส W", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงค้าง รหัส C", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงค้าง รหัส V", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงค้าง รหัส O", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงค้าง รหัส S", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินภาษีคงค้าง", 4, jgexAlignRight, , , bHaveVat)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงค้างทั้งสิ้น", 4, jgexAlignRight)
   
   m_TotalWidth = 22
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   grdData.Columns(1).Width = 660
'   grdData.Columns(2).Width = 1650
'   grdData.Columns(3).Width = 1650
'   grdData.Columns(4).Width = 1545
'   grdData.Columns(5).Width = 1545
'   grdData.Columns(6).Width = 1670
'   grdData.Columns(7).Width = 1670
'   grdData.Columns(8).Width = 1670
   
   Call mCArray.Init(COL.count)
   
   
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   
   Set fmtCon = grdData.FmtConditions.Add(COL.seq + 1, jgexEqual, "")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True


   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function A2_GetLastPSName() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetLastPSName", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

       
   cboRecName.Text = gSaSc.SASDGetValue(rcode, "RECORDER_NAME")
   txtRecPos.Text = gSaSc.SASDGetValue(rcode, "RECORDER_POS")
   cboExaminerName.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_NAME")
   txtExaminerPos.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_POS")
   cboSignatoryName.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_NAME")
   txtSignatoryPos1.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS1")
   txtSignatoryPos2.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS2")
   txtSignatoryPos3.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS3")

   A2_GetLastPSName = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetLastPSName")
   err.Raise gErrhandler.LastErrNo, "A2_GetLastPSName", gErrhandler.LastErrMsg
End Function
Private Function A2_GetPursueInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   Dim addr As OrgAddressType
   Dim bHaveFlag As Boolean
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_NO", txtPurInvNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_GetPursueInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   txtPurInvNo.Text = gSaSc.SASDGetValue(rcode, "PUR_INV_NO")
   txtPurInvNo.tag = gSaSc.SASDGetValue(rcode, "PUR_INV_ID")
   txtBudgetYear.Text = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR")
 
   mskDate(CDATE_PUR_INV_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "PUR_INV_DATE"))
   mskDate(CDATE_BS_CHECK_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "BS_CHECK_DATE"))
   txtOrgCode.Text = Format_Org(gSaSc.SASDGetValue(rcode, "ORG_FULLCODE"))
   txtOrgCode.tag = gSaSc.SASDGetValue(rcode, "ORG_ID")
   txtOrgName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")
   mskOrg.Text = Format_Org(gSaSc.SASDGetValue(rcode, "RENT_ORG_CODE"))
   mskOrg.tag = gSaSc.SASDGetValue(rcode, "RENT_ORG_ID")
   txtRentOrgName.Text = gSaSc.SASDGetValue(rcode, "RENT_ORG_NAME")
   addr.addrNo = gSaSc.SASDGetValue(rcode, "ORG_ADDR_NO")
   addr.addrMoo = gSaSc.SASDGetValue(rcode, "ORG_ADDR_MOO")
   addr.addrBuilding = gSaSc.SASDGetValue(rcode, "ORG_ADDR_BUILDING")
   addr.addrRoad = gSaSc.SASDGetValue(rcode, "ORG_ADDR_ROAD")
   addr.addrTumbon = gSaSc.SASDGetValue(rcode, "ORG_ADDR_TUMBON")
   addr.addrAmphur = gSaSc.SASDGetValue(rcode, "ORG_ADDR_AMPHUR")
   addr.addrPostCode = gSaSc.SASDGetValue(rcode, "ORG_ADDR_POSTCODE")
   addr.addrPrvName = gSaSc.SASDGetValue(rcode, "ORG_PRV_NAME")
   addr.addrPrvCode = gSaSc.SASDGetValue(rcode, "ORG_PRV_CODE")
   txtAddress.Text = Format_Address(addr, full_addr)
   txtDocNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   cboRenterType.Text = GetRenterTypeDesc(gSaSc.SASDGetValue(rcode, "RENTER_TYPE"))
   txtRenterCode.Text = gSaSc.SASDGetValue(rcode, "RENTER_CODE")
   txtRenterCode.tag = gSaSc.SASDGetValue(rcode, "RENTER_ID")
   txtRenterName.Text = Format_RenterName(gSaSc.SASDGetValue(rcode, "RENTER_TITLE_NAME"), _
                           gSaSc.SASDGetValue(rcode, "RENTER_FIRST_NAME"), gSaSc.SASDGetValue(rcode, "RENTER_LAST_NAME"))
   txtRenterAddr.Text = gSaSc.SASDGetValue(rcode, "DOC_ADDR1")
   txtRenterTel.Text = gSaSc.SASDGetValue(rcode, "DOC_TEL")
   txtRenterFax.Text = gSaSc.SASDGetValue(rcode, "DOC_FAX")
   cboRecName.Text = gSaSc.SASDGetValue(rcode, "RECORDER_NAME")
   txtRecPos.Text = gSaSc.SASDGetValue(rcode, "RECORDER_POS")
   cboSignatoryName.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_NAME")
   txtSignatoryPos1.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS1")
   txtSignatoryPos2.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS2")
   txtSignatoryPos3.Text = gSaSc.SASDGetValue(rcode, "SIGNATORY_POS3")
   cboExaminerName.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_NAME")
   txtExaminerPos.Text = gSaSc.SASDGetValue(rcode, "EXAMINER_POS")
   mStepFlag = gSaSc.SASDGetValue(rcode, "STEP_FLAG")
   
   txtReplyDocNo.Text = gSaSc.SASDGetValue(rcode, "REPLY_DOC_NO")
   If gSaSc.SASDGetValue(rcode, "REPLY_DOC_DATE") <> "" Then
      mskDate(CDATE_REPLY_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "REPLY_DOC_DATE"))
   End If
   
   txtReplyReason.Text = gSaSc.SASDGetValue(rcode, "REPLY_REASON")
   cboReplyName.Text = gSaSc.SASDGetValue(rcode, "REPLY_NAME")
   txtReplyPos.Text = gSaSc.SASDGetValue(rcode, "REPLY_POS")
   
   If mStepFlag = "A" And txtReplyDocNo.Text <> "" Then
      lblStatus.Caption = STEP_FLAG_RE_DESC
   ElseIf mStepFlag = "A" Then
      lblStatus.Caption = STEP_FLAG_A_DESC
   Else
      lblStatus.Caption = STEP_FLAG_M_DESC
   End If
   
   If txtReplyDocNo.Text = "" Then
      cmdReply.Caption = REPLY_CMD_NAME
   Else
      cmdReply.Caption = EDIT_REPLY_CMD_NAME
   End If

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, COL.count, rcode)
   mCArray.Clear
   bHaveFlag = False
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
     
      Call cls.SetValue(i, "RECORD")
      pData(COL.seq) = i + 1
      pData(COL.REF_DOC_ID) = cls.GetValue(i)
      pData(COL.REF_DOC_TYPE) = cls.GetValue(i)
      pData(COL.RENT_YEAR_MONTH) = cls.GetValue(i)
      pData(COL.REF_DOC_NO) = cls.GetValue(i)
      pData(COL.doc_no) = cls.GetValue(i)
      pData(COL.doc_date) = ThaiDate(cls.GetValue(i))
      pData(COL.DUE_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.inv_amt) = Format_Money(cls.GetValue(i))
      pData(COL.SEND_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.TOT_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.W_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.V_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.O_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.S_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.VAT_REMAIN_AMT) = Format_Money(cls.GetValue(i))
      
      If pData(COL.VAT_REMAIN_AMT) <> "-" Then
         bHaveFlag = True
      End If
      
      mCArray.Add pData
   Next i
   
   Call initGrid(bHaveFlag)
   
   A2_GetPursueInvoice = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call OnGridChange
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetPursueInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_GetPursueInvoice", gErrhandler.LastErrMsg
End Function

Private Sub GetData()
On Error GoTo ErrHandle
   
   If Not AccValidate_Lengh(txtPurInvNo.Text, "เอกสารเลขที่", 1, 20, True) Then
      mLock.UnlockUI
      If txtPurInvNo.Visible And txtPurInvNo.Enabled Then
         txtPurInvNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   
   If Not A2_GetPursueInvoice Then
      Call SetButton(Initial)
   Else
      Call SetButton(Ready)
   End If
   
   If txtDocNo.Text <> "" Then
      cmdEdit.Visible = False
      cmdDelete.Visible = False
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub


Private Sub cboExaminerName_Change()
On Error GoTo ErrHandle

   txtExaminerPos.Text = cboExaminerName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExaminerName_Click()
On Error GoTo ErrHandle

   txtExaminerPos.Text = cboExaminerName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecName_Change()
On Error GoTo ErrHandle
   txtRecPos.Text = cboRecName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecName_Click()
On Error GoTo ErrHandle
   txtRecPos.Text = cboRecName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle
   txtRenterCode.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReplyName_Change()
On Error GoTo ErrHandle

   txtReplyPos.Text = cboReplyName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReplyName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReplyName_Click()
On Error GoTo ErrHandle
   
   txtReplyPos.Text = cboReplyName.Text2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReplyName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Change()
On Error GoTo ErrHandle
   txtSignatoryPos1.Text = cboSignatoryName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Click()
On Error GoTo ErrHandle

   txtSignatoryPos1.Text = cboSignatoryName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   mUpdFlag = ""
   Call SetButton(Add)
   Call A2_GetLastPSName
   cboRenterType.listindex = 0
   mLock.UnlockUI
   mskDate(CDATE_PUR_INV_DATE).SetFocus
   
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   txtRentOrgName.Text = gUser.org_name
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateAddDetail() As Boolean
On Error GoTo ErrHandle
ValidateAddDetail = False
   
   If Not AccValidate_Org_Ex(mskOrg, txtRentOrgName, "ผู้ให้เช่า") Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, Label7.Caption, 4, 4, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(cboRenterType.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทผู้เช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      If cboRenterType.Enabled Then cboRenterType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRenterCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสผู้เช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRenterName.Text) = "" Then
      If Not E2_GetRenter(txtRenterCode, txtRenterName, cboRenterType) Then
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(0)
         If txtRenterCode.Enabled Then txtRenterCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
ValidateAddDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAddDetail")
   err.Raise gErrhandler.LastErrNo, "ValidateAddDetail", gErrhandler.LastErrMsg
End Function

Private Sub OnGridChange()
On Error GoTo ErrHandle
Dim i As Long
Dim Sum() As Double
Dim pData() As String
   
   ReDim Sum(0 To COL.count) As Double
   ReDim pData(0 To COL.count) As String
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   For i = 1 To mCArray.ItemCount
      mCArray(i, COL.seq) = i
      Sum(COL.inv_amt) = Sum(COL.inv_amt) + Unformat_Money(mCArray(i, COL.inv_amt))
      Sum(COL.TOT_REMAIN_AMT) = Sum(COL.TOT_REMAIN_AMT) + Unformat_Money(mCArray(i, COL.TOT_REMAIN_AMT))
      Sum(COL.SEND_AMT) = Sum(COL.SEND_AMT) + Unformat_Money(mCArray(i, COL.SEND_AMT))
      Sum(COL.W_REMAIN_AMT) = Sum(COL.W_REMAIN_AMT) + Unformat_Money(mCArray(i, COL.W_REMAIN_AMT))
      Sum(COL.C_REMAIN_AMT) = Sum(COL.C_REMAIN_AMT) + Unformat_Money(mCArray(i, COL.C_REMAIN_AMT))
      Sum(COL.V_REMAIN_AMT) = Sum(COL.V_REMAIN_AMT) + Unformat_Money(mCArray(i, COL.V_REMAIN_AMT))
      Sum(COL.O_REMAIN_AMT) = Sum(COL.O_REMAIN_AMT) + Unformat_Money(mCArray(i, COL.O_REMAIN_AMT))
      Sum(COL.S_REMAIN_AMT) = Sum(COL.S_REMAIN_AMT) + Unformat_Money(mCArray(i, COL.S_REMAIN_AMT))
      Sum(COL.VAT_REMAIN_AMT) = Sum(COL.VAT_REMAIN_AMT) + Unformat_Money(mCArray(i, COL.VAT_REMAIN_AMT))
   Next i
   
   pData(COL.REF_DOC_NO) = "รวมทั้งสิ้น"
   pData(COL.inv_amt) = Format_Money(CStr(Sum(COL.inv_amt)))
   pData(COL.TOT_REMAIN_AMT) = Format_Money(CStr(Sum(COL.TOT_REMAIN_AMT)))
   pData(COL.SEND_AMT) = Format_Money(CStr(Sum(COL.SEND_AMT)))
   pData(COL.W_REMAIN_AMT) = Format_Money(CStr(Sum(COL.W_REMAIN_AMT)))
   pData(COL.C_REMAIN_AMT) = Format_Money(CStr(Sum(COL.C_REMAIN_AMT)))
   pData(COL.V_REMAIN_AMT) = Format_Money(CStr(Sum(COL.V_REMAIN_AMT)))
   pData(COL.O_REMAIN_AMT) = Format_Money(CStr(Sum(COL.O_REMAIN_AMT)))
   pData(COL.S_REMAIN_AMT) = Format_Money(CStr(Sum(COL.S_REMAIN_AMT)))
   pData(COL.VAT_REMAIN_AMT) = Format_Money(CStr(Sum(COL.VAT_REMAIN_AMT)))

   mCArray.Add pData
   
   
   
   
BEFORE_EXIT:
   mCGridEx.Rebind
   cmdDelDetail.Enabled = (iMode = Add Or iMode = edit) And mCArray.ItemCount > 0
   cmdDelDetail.Visible = (iMode = Add Or iMode = edit) And mCArray.ItemCount > 0
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGridChange")
   err.Raise gErrhandler.LastErrNo, "OnGridChange", gErrhandler.LastErrMsg
End Sub

Private Sub OnCmdAddDetailClick()
On Error GoTo ErrHandle
   Dim frm As frmACCS211_1
   Dim tmpArray As CgrdArray
   
   Set tmpArray = New CgrdArray
   Set frm = New frmACCS211_1
   
   If Not ValidateAddDetail Then GoTo BEFORE_EXIT
   
   Call tmpArray.Init(COL.count)
   If mCArray.ItemCount > 0 Then Call mCArray.Remove(mCArray.ItemCount)
   
   Call CloneMarray(mCArray, tmpArray)
   
   Set frm.pOldCGridArray = tmpArray
   frm.pRenterId = txtRenterCode.tag
   frm.pBudgetYear = txtBudgetYear.Text
   frm.pRentOrgId = mskOrg.tag
   Load frm
   
   If Not frm.pLoadComplete Then
      Call CloneMarray(tmpArray, mCArray)
      Call OnGridChange
      GoTo BEFORE_EXIT
   End If
   frm.Show vbModal
   
   If frm.pCancel Then
      Call CloneMarray(tmpArray, mCArray)
      Call OnGridChange
      GoTo BEFORE_EXIT
   End If
   Call CloneMarray(frm.pRightArray, mCArray)
   Call OnGridChange
   
   
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdAddDetailClick")
   err.Raise gErrhandler.LastErrNo, "OnCmdAddDetailClick", gErrhandler.LastErrMsg
End Sub



Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdAddDetailClick
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      Call SetButton(Initial)
   Else
      Call GetData
   End If
   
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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelDetail_Click()
On Error GoTo ErrHandle

   Dim row As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดเอกสารอ้างอิง"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   
   
   row = grdData.row
   
   mCArray.Remove mCArray.ItemCount
   
   If mCArray.ItemCount <= 0 Or row < 1 Or iMode = Ready Or iMode = Initial Then GoTo BEFORE_EXIT
   
   mCArray.Remove row
   
   Call OnGridChange
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not A2_DelPursueInvoice Then GoTo BEFORE_EXIT
   Call SetButton(Initial, True)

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   
   Call SetButton(edit)
   mUpdFlag = EDIT_FLAG
   mLock.UnlockUI
   mskDate(CDATE_PUR_INV_DATE).SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS206p
   Dim clsRep As clsReport
   Dim mErrCode As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Load frmPreview
   Set frm = New frmACCS206p
   Set clsRep = New clsRptACCF215
   Set clsRep.VSPrinter = frmPreview.mSVSP

   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   Load frmPreview
   

   If frm.pCancel Then GoTo BEFORE_EXIT

   Call clsRep.AddParam(txtPurInvNo.Text, "PUR_INV_NO")
   Call clsRep.AddParam(frm.pFontThai, "THAI_NUMBER")
   Call clsRep.AddParam(frm.pFormal, "FORMAL")
   If Not clsRep.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   Set frmPreview = Nothing
  Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frmPreview = Nothing
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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

   If Not OnCmdOrgClick(mskOrg, txtRentOrgName) Then
      GoTo BEFORE_EXIT
   End If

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

Private Sub cmdPurInvNo_Click()
On Error GoTo ErrHandle

   Call OnCmdSearchClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPurInvNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle
   Dim mCls As clsRenter
   Call OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType, mCls)
   If mCls Is Nothing Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mCls.gRenterID
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Reply_data() As Boolean
On Error GoTo ErrHandle

   Validate_Reply_data = False
   
   If Not AccValidate_Lengh(txtReplyDocNo.Text, lblReplyDocNo.Caption, 1, 40, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtReplyDocNo.Visible And txtReplyDocNo.Enabled Then
         txtReplyDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CDATE_REPLY_DATE).Text, lblReplyDocDate.Caption, True, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If mskDate(CDATE_REPLY_DATE).Visible And mskDate(CDATE_REPLY_DATE).Enabled Then
         mskDate(CDATE_REPLY_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtReplyReason.Text, lblReplyReason.Caption, 1, 250, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtReplyReason.Visible And txtReplyReason.Enabled Then
         txtReplyReason.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboReplyName.Text, lblReplyName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboReplyName.Visible And cboReplyName.Enabled Then
         cboReplyName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtReplyPos.Text, lblReplyPos.Caption, 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtReplyPos.Visible And txtReplyPos.Enabled Then
         txtReplyPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CDATE_REPLY_DATE).Text, mskDate(CDATE_PUR_INV_DATE).Text, "วันที่ตอบรับ", "ลงวันที่", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(2)
         If mskDate(CDATE_REPLY_DATE).Enabled Then mskDate(CDATE_REPLY_DATE).SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CDATE_REPLY_DATE).Text, txtDocDate.Text, "วันที่ตอบรับ", "วันที่หนังสือ", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(2)
         If mskDate(CDATE_REPLY_DATE).Enabled Then mskDate(CDATE_REPLY_DATE).SetFocus
         GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   Call cls.AddCombo(cboReplyName, True)
   If Not cls.Validate Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboReplyName.Visible And cboReplyName.Enabled Then
         cboReplyName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_Reply_data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Reply_data")
   err.Raise gErrhandler.LastErrNo, "Validate_Reply_data", gErrhandler.LastErrMsg
End Function

Private Function Validate_data() As Boolean
On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Dim mClsOrg As clsOrg
   Dim i As Long
   
Validate_data = False
   
   If Not AccValidate_Date(mskDate(CDATE_PUR_INV_DATE).Text, "ลงวันที่", True, True) Then
      mLock.UnlockUI
      If mskDate(CDATE_PUR_INV_DATE).Enabled Then mskDate(CDATE_PUR_INV_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskDate(CDATE_BS_CHECK_DATE).Text, "วันที่ตรวจสอบรายงานเงินฝากกระทรวงการคลัง", True, True) Then
      mLock.UnlockUI
      If mskDate(CDATE_BS_CHECK_DATE).Enabled Then mskDate(CDATE_BS_CHECK_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
           
   If Not AccValidate_Date_Compare(mskDate(CDATE_BS_CHECK_DATE).Text, mskDate(CDATE_PUR_INV_DATE).Text, "วันที่ตรวจสอบรายงานเงินฝากกระทรวงการคลัง", "ลงวันที่", DATECMP_GREATER) Then
         mLock.UnlockUI
         If mskDate(CDATE_BS_CHECK_DATE).Enabled Then mskDate(CDATE_BS_CHECK_DATE).SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ค่าเช่าของปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If Not ValidateAddDetail Then GoTo BEFORE_EXIT
      
   
   If mCArray.ItemCount <= 0 Then
      MsgBox GetMsg(Missing_Data, "รายละเอียดเอกสารอ้างอิง อย่างน้อย 1 รายการ "), vbExclamation, MSG_TITLE_EXCLAMATION
     mLock.UnlockUI
     If cmdAddDetail.Enabled And cmdAddDetail.Visible Then cmdAddDetail.SetFocus
     GoTo BEFORE_EXIT
   End If
   
   
   For i = 1 To mCArray.ItemCount - 1
   
      If Not AccValidate_Date_FromTo(mCArray(i, COL.DUE_DATE), mskDate(CDATE_PUR_INV_DATE).Text, "วันที่ครบกำหนดชำระ ( เลขที่เอกสารอ้างอิง " & mCArray(i, COL.REF_DOC_NO) & " )", "ลงวันที่", True, True) Then
         mLock.UnlockUI
         If mskDate(CDATE_PUR_INV_DATE).Enabled Then mskDate(CDATE_PUR_INV_DATE).SetFocus
         grdData.row = i
         GoTo BEFORE_EXIT
      End If

   Next i
      
   If cboRecName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboRecName.Enabled Then cboRecName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtRecPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If txtRecPos.Enabled Then txtRecPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboExaminerName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtExaminerPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If txtExaminerPos.Enabled Then txtExaminerPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboSignatoryName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtSignatoryPos1.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ลงนาม 1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If txtSignatoryPos1.Enabled Then txtSignatoryPos1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsValidateCboOfficer
   
   If Not cls.AddCombo(cboRecName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboRecName.Enabled Then cboRecName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboExaminerName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboSignatoryName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
      
      
Validate_data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_data")
   err.Raise gErrhandler.LastErrNo, "Validate_data", gErrhandler.LastErrMsg
End Function

Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sInvId As String
Dim sDccId As String

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_DATE", DateDMY2YMD(mskDate(CDATE_PUR_INV_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BS_CHECK_DATE", DateDMY2YMD(mskDate(CDATE_BS_CHECK_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", txtRenterCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", Trim$(txtRecPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_NAME", Trim$(cboRecName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORDER_POS", Trim$(txtRecPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_NAME", Trim$(cboExaminerName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_POS", Trim$(txtExaminerPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_NAME", Trim$(cboSignatoryName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS1", Trim$(txtSignatoryPos1.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS2", Trim$(txtSignatoryPos2.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS3", Trim$(txtSignatoryPos3.Text)) Then GoTo BEFORE_EXIT
   
   If iMode = edit Then
      If Not SASDAddVar(gSaSc, pSASD, "UPD_FLAG", mUpdFlag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REPLY_DOC_NO", Trim$(txtReplyDocNo.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REPLY_DOC_DATE", DateDMY2YMD(mskDate(CDATE_REPLY_DATE).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REPLY_REASON", Trim$(txtReplyReason.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REPLY_NAME", Trim$(cboReplyName.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "REPLY_POS", Trim$(txtReplyPos.Text)) Then GoTo BEFORE_EXIT
   End If

   
   For i = 0 To mCArray.ItemCount - 2
      If InStr(mCArray(i + 1, COL.REF_DOC_TYPE), "IN") <> 0 Then
         sInvId = mCArray(i + 1, COL.REF_DOC_ID)
         sDccId = ""
      Else
         sInvId = ""
         sDccId = mCArray(i + 1, COL.REF_DOC_ID)
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "INV_ID", sInvId, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DCC_ID", sDccId, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_AMT", Unformat_Money(mCArray(i + 1, COL.SEND_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TOT_REMAIN_AMT", Unformat_Money(mCArray(i + 1, COL.TOT_REMAIN_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "W_REMAIN_AMT", Unformat_Money(mCArray(i + 1, COL.W_REMAIN_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "C_REMAIN_AMT", Unformat_Money(mCArray(i + 1, COL.C_REMAIN_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "V_REMAIN_AMT", Unformat_Money(mCArray(i + 1, COL.V_REMAIN_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "O_REMAIN_AMT", Unformat_Money(mCArray(i + 1, COL.O_REMAIN_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "S_REMAIN_AMT", Unformat_Money(mCArray(i + 1, COL.S_REMAIN_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_REMAIN_AMT", Unformat_Money(mCArray(i + 1, COL.VAT_REMAIN_AMT)), i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT_N", mCArray.ItemCount - 1) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_ID", txtPurInvNo.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PUR_INV_NO", txtPurInvNo.Text) Then GoTo BEFORE_EXIT
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function
Private Function A2_InsPursueInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_InsPursueInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   txtPurInvNo.Text = gSaSc.SASDGetValue(rcode, "PUR_INV_NO")
   lblStatus.Caption = STEP_FLAG_A_DESC
   
   A2_InsPursueInvoice = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_InsPursueInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_InsPursueInvoice", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdPursueInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdPursueInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_UpdPursueInvoice = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdPursueInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_UpdPursueInvoice", gErrhandler.LastErrMsg
End Function


Private Function A2_DelPursueInvoice() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_DelPursueInvoice", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_DelPursueInvoice = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_DelPursueInvoice")
   err.Raise gErrhandler.LastErrNo, "A2_DelPursueInvoice", gErrhandler.LastErrMsg
End Function


Private Sub cmdReply_Click()
On Error GoTo ErrHandle

   Call SetButton(accept)
'   Call ClearReplyContorl
   mUpdFlag = REPLY_FLAG
   stbMainMenu.Selected(2) = True
   If txtReplyDocNo.Visible And txtReplyDocNo.Enabled Then
      txtReplyDocNo.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdReply_Click")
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
   
   If mUpdFlag = REPLY_FLAG Then
      If Not Validate_Reply_data Then GoTo BEFORE_EXIT
   Else
      If Not Validate_data Then GoTo BEFORE_EXIT
   End If
   
   If iMode = Add Then
      If Not A2_InsPursueInvoice Then GoTo BEFORE_EXIT
   Else
      If Not A2_UpdPursueInvoice Then GoTo BEFORE_EXIT
   End If
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnCmdSearchClick
   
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

'==================================== Event ====================================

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
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   'cmdPrint.tag = "PRINT"
   cmdDelete.tag = "DELETE"
   cmdReply.tag = "REPLY"
   cmdPurInvNo.tag = cmdSearch.tag
   Call InitForm_Style(Me, True, True)
   Call SetUI
   
   If bFromS215 Then
      txtPurInvNo.Text = sInvNO
      Call GetData
      Call SetMode(Me, Initial)
      txtPurInvNo.Locked = True
      cmdAdd.Visible = False
      cmdSearch.Visible = False
      cmdPurInvNo.Enabled = False
   ElseIf bFromS251 Then
      txtPurInvNo.Text = mRefDonNo
      Call GetData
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


Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   If bFromS251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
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

Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   If mCArray(grdData.row, COL.REF_DOC_NO) = "รวมทั้งสิ้น" Then
      cmdDelDetail.Enabled = False
   Else
      cmdDelDetail.Enabled = (iMode = Add Or iMode = edit) And mCArray.ItemCount > 0
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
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


Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   
   mskOrg.tag = ""
   txtRentOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtRentOrgName.Text = cls.org_name
   
BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX  As Long
   For iX = 0 To FrameTab.count - 1
      FrameTab(iX).Visible = CBool(iX = Index)
   Next
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function IncrTabIndex(ByRef ctrl As control, ByRef TabIndex As Long)
On Error GoTo ErrHandle
   ctrl.TabIndex = TabIndex
   If TypeOf ctrl Is CommandButton Then
      ctrl.TabStop = True
   End If
   
'   If Not ctrl.Enabled Then
'      ctrl.TabStop = False
'   End If
   
   TabIndex = TabIndex + 1
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IncrTabIndex")
   err.Raise gErrhandler.LastErrNo, "IncrTabIndex", gErrhandler.LastErrMsg
End Function
Private Sub SetButton_Detail(bVal As Boolean)
On Error GoTo ErrHandle
   
   cmdDelDetail.Enabled = bVal
   cmdDelDetail.Visible = mCArray.ItemCount > 0
   bVal = bVal And mCArray.ItemCount = 0
   
   cmdRenter.Enabled = bVal
   txtRenterCode.Locked = Not bVal
   cboRenterType.Enabled = bVal
   txtBudgetYear.Locked = Not bVal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_Detail")
   err.Raise gErrhandler.LastErrNo, "SetButton_Detail", gErrhandler.LastErrMsg
End Sub
Private Sub SetUI()
On Error GoTo ErrHandle
   Dim i As Long
   
   i = 0
   
   Call IncrTabIndex(txtPurInvNo, i)
   Call IncrTabIndex(cmdPurInvNo, i)
   Call IncrTabIndex(cmdAdd, i)
   Call IncrTabIndex(cmdEdit, i)
   Call IncrTabIndex(cmdSearch, i)
   'Call IncrTabIndex(cmdPrint, i)
   Call IncrTabIndex(mskDate(CDATE_PUR_INV_DATE), i)
   Call IncrTabIndex(cmdDate(CDATE_PUR_INV_DATE), i)
   Call IncrTabIndex(mskDate(CDATE_BS_CHECK_DATE), i)
   Call IncrTabIndex(cmdDate(CDATE_BS_CHECK_DATE), i)
   Call IncrTabIndex(txtOrgCode, i)
   Call IncrTabIndex(txtOrgName, i)
   Call IncrTabIndex(mskOrg, i)
   Call IncrTabIndex(cmdOrg, i)
   Call IncrTabIndex(txtRentOrgName, i)
   Call IncrTabIndex(txtAddress, i)
   Call IncrTabIndex(txtDocNo, i)
   Call IncrTabIndex(txtDocDate, i)

   Call IncrTabIndex(txtBudgetYear, i)
   Call IncrTabIndex(cboRenterType, i)
   Call IncrTabIndex(txtRenterCode, i)
   Call IncrTabIndex(cmdRenter, i)
   Call IncrTabIndex(txtRenterName, i)
   Call IncrTabIndex(txtRenterTel, i)
   Call IncrTabIndex(txtRenterAddr, i)
   Call IncrTabIndex(txtRenterFax, i)
   Call IncrTabIndex(cmdAddDetail, i)
   Call IncrTabIndex(cmdDelDetail, i)
   Call IncrTabIndex(stbMainMenu, i)
   
   Call IncrTabIndex(cboRecName, i)
   Call IncrTabIndex(txtRecPos, i)
   Call IncrTabIndex(cboExaminerName, i)
   Call IncrTabIndex(txtExaminerPos, i)
   Call IncrTabIndex(cboSignatoryName, i)
   Call IncrTabIndex(txtSignatoryPos1, i)
   Call IncrTabIndex(txtSignatoryPos2, i)
   Call IncrTabIndex(txtSignatoryPos3, i)
   
   Call IncrTabIndex(txtReplyDocNo, i)
   Call IncrTabIndex(mskDate(CDATE_REPLY_DATE), i)
   Call IncrTabIndex(cmdDate(CDATE_REPLY_DATE), i)
   Call IncrTabIndex(txtReplyReason, i)
   Call IncrTabIndex(cboReplyName, i)
   Call IncrTabIndex(txtReplyPos, i)
   
   Call IncrTabIndex(cmdSave, i)
   Call IncrTabIndex(cmdCancel, i)
   Call IncrTabIndex(cmdExit, i)

   Call initGrid
   Call Set_TabMenu
   Call SetButton(Initial)
   Call InitCboOffice
   Call initCombo
   
   cmdDate(CDATE_BS_CHECK_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CDATE_PUR_INV_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CDATE_REPLY_DATE).Picture = LoadResPicture("CALENDAR", 0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub initCombo()
On Error GoTo ErrHandle

   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.listindex = -1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub
   
Private Sub SetButton(sMode As Enum_ScrMode, Optional bClearDocNo As Boolean = False)
On Error GoTo ErrHandle
   
   iMode = sMode
   If sMode = accept Then iMode = edit
   If gUser.ORG_ID <> txtOrgCode.tag And iMode = Ready Then
      iMode = Initial
   End If
   Call SetMode(Me, iMode)
   
   Call EnabledReplyControl(False)
   
   Select Case sMode
      
      Case Initial
         Call ClearField(bClearDocNo)
         cmdAddDetail.Visible = False
         cmdDelDetail.Visible = False
         Call EnabledControl(False)
         Call SetButton_Detail(False)
         cmdReply.Visible = False
         cmdReply.Enabled = False
         lblStatus.Visible = False
         
      Case Add, edit
         If sMode = Add Then
            lblStatus.Visible = False
            Call ClearField(True)
         Else
            lblStatus.Visible = True
         End If
         cmdAddDetail.Visible = True
         cmdDelDetail.Visible = True
         Call EnabledControl(True)
         Call SetButton_Detail(True)
         cmdReply.Visible = False
         cmdReply.Enabled = False
         
         If gUser.IsOrgCenter And sMode = Add Then
            mskOrg.Enabled = True
            cmdOrg.Enabled = True
         Else
            mskOrg.Enabled = False
            cmdOrg.Enabled = False
         End If
         
      Case Ready
         cmdAddDetail.Visible = True
         cmdDelDetail.Visible = True
         Call EnabledControl(False)
         Call SetButton_Detail(False)
         grdData.Enabled = True
         
         If gUser.ORG_ID = mskOrg.tag And mStepFlag = "A" Then
            cmdReply.Visible = True
            cmdReply.Enabled = True
         Else
            cmdReply.Visible = False
            cmdReply.Enabled = False
         End If
         
         lblStatus.Visible = True
         
      Case accept
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdReply.Visible = True
         cmdReply.Enabled = False
         
         Call EnabledControl(False)
         Call SetButton_Detail(False)
         grdData.Enabled = True
         
         Call EnabledReplyControl(True)
         lblStatus.Visible = True
         
   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setButton")
   err.Raise gErrhandler.LastErrNo, "setButton", gErrhandler.LastErrMsg
End Sub

Private Sub EnabledReplyControl(bVal As Boolean)
On Error GoTo ErrHandle

   txtReplyDocNo.Locked = Not bVal
   mskDate(CDATE_REPLY_DATE).Enabled = bVal
   cmdDate(CDATE_REPLY_DATE).Enabled = bVal
   txtReplyReason.Locked = Not bVal
   cboReplyName.Enabled = bVal
   txtReplyPos.Locked = Not bVal
   
   If bVal Then
      lblReplyDocNo.ForeColor = CONST_TEXT_BLUE
      lblReplyDocDate.ForeColor = CONST_TEXT_BLUE
      lblReplyReason.ForeColor = CONST_TEXT_BLUE
      lblReplyName.ForeColor = CONST_TEXT_BLUE
      lblReplyPos.ForeColor = CONST_TEXT_BLUE
   Else
      lblReplyDocNo.ForeColor = CONST_TEXT_BLACK
      lblReplyDocDate.ForeColor = CONST_TEXT_BLACK
      lblReplyReason.ForeColor = CONST_TEXT_BLACK
      lblReplyName.ForeColor = CONST_TEXT_BLACK
      lblReplyPos.ForeColor = CONST_TEXT_BLACK
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledReplyControl")
   err.Raise gErrhandler.LastErrNo, "EnabledReplyControl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearReplyContorl()
On Error GoTo ErrHandle

   txtReplyDocNo.Text = ""
   mskDate(CDATE_REPLY_DATE).Text = gConstMskDate
   txtReplyReason.Text = ""
   cboReplyName.Text = ""
   txtReplyPos.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearReplyContorl")
   err.Raise gErrhandler.LastErrNo, "ClearReplyContorl", gErrhandler.LastErrMsg
End Sub

Private Sub EnabledControl(bVal As Boolean)
On Error GoTo ErrHandle
   
   mskDate(CDATE_BS_CHECK_DATE).Enabled = bVal
   mskDate(CDATE_PUR_INV_DATE).Enabled = bVal
   cmdDate(CDATE_BS_CHECK_DATE).Enabled = bVal
   cmdDate(CDATE_PUR_INV_DATE).Enabled = bVal
   cboExaminerName.Enabled = bVal
   cboRecName.Enabled = bVal
   cboSignatoryName.Enabled = bVal
   txtRecPos.Locked = Not bVal
   txtExaminerPos.Locked = Not bVal
   txtSignatoryPos1.Locked = Not bVal
   txtSignatoryPos2.Locked = Not bVal
   txtSignatoryPos3.Locked = Not bVal
   txtRenterCode.Locked = bVal
   cmdRenter.Enabled = bVal
   cmdAddDetail.Enabled = bVal
   cmdDelDetail.Enabled = bVal And (mCArray.ItemCount > 0)
   cmdPurInvNo.Enabled = Not bVal And cBoolTag(cmdPurInvNo.tag)
   txtPurInvNo.Locked = bVal
   grdData.Enabled = bVal
   
   mskOrg.Enabled = bVal
   cmdOrg.Enabled = bVal
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledControl")
   err.Raise gErrhandler.LastErrNo, "EnabledControl", gErrhandler.LastErrMsg
End Sub

Private Sub InitCboOffice()
On Error GoTo ErrHandle

   cboExaminerName.Clone = gCboOfficer
   cboExaminerName.LockLevel = cbsOffice
   cboRecName.Clone = gCboOfficer
   cboRecName.LockLevel = cbsOffice
   cboSignatoryName.Clone = gCboOfficer
   cboSignatoryName.LockLevel = cbsOffice
   cboReplyName.Clone = gCboOfficer
   cboReplyName.LockLevel = cbsOffice
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboOffice")
   err.Raise gErrhandler.LastErrNo, "InitCboOffice", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional bClearDocNo As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control
   
   For Each ctrl In Me.Controls
      If ctrl.name <> txtPurInvNo.name Then
         Call ClearControlData(ctrl)
      Else
         If bClearDocNo Then Call ClearControlData(ctrl)
      End If
   Next ctrl
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub txtBudgetYear_Change()
   On Error GoTo ErrHandle
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPurInvNo_Change()
On Error GoTo ErrHandle
      
   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call ClearField
   Call SetButton(Initial)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPurInvNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtPurInvNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If KeyAscii <> vbKeyReturn Or iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   If bFromS215 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPurInvNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle
   
   txtRenterName.Text = ""
   txtRenterTel.Text = ""
   txtRenterAddr.Text = ""
   txtRenterCode.tag = ""
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnGetRenter()
On Error GoTo ErrHandle
   
   Dim cls As clsRenter
   Set cls = New clsRenter
   If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, cls) Then GoTo BEFORE_EXIT
   txtRenterCode.tag = cls.gRenterID
   txtRenterTel.Text = cls.gRenterTel
   txtRenterFax.Text = cls.gRenterFax
   txtRenterAddr.Text = cls.gRenterAddr
   
BEFORE_EXIT:
   mLock.UnlockUI
   txtRenterCode.SetFocus
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGetRenter")
   err.Raise gErrhandler.LastErrNo, "OnGetRenter", gErrhandler.LastErrMsg
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call OnGetRenter
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtrenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnCmdSearchClick()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS211s
   Set frm = New frmACCS211s
   
   Load frm
   frm.Show vbModal
   If frm.pCancel Then GoTo BEFORE_EXIT
   txtPurInvNo.Text = frm.pPUR_INV_NO
'   mStepFlag = frm.pStepFlag
'
'   If mStepFlag = "M" Then
'      lblStatus.Caption = STEP_FLAG_M_DESC
'   Else
'      lblStatus.Caption = STEP_FLAG_A_DESC
'   End If
   
   Call GetData
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCmdSearchClick")
   err.Raise gErrhandler.LastErrNo, "OnCmdSearchClick", gErrhandler.LastErrMsg
End Sub


