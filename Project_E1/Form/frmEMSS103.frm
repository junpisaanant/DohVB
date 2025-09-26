VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS103 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdImport 
      Caption         =   "นำเข้าไฟล์"
      Height          =   375
      Left            =   8310
      TabIndex        =   113
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   37
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   62
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   35
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   34
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   40
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraSender 
         BackColor       =   &H00E8EFE0&
         Height          =   3765
         Left            =   870
         TabIndex        =   73
         Top             =   2280
         Visible         =   0   'False
         Width           =   11280
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   8340
            Style           =   1  'Graphical
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   960
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   5
            Left            =   2460
            Style           =   1  'Graphical
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   2115
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   2445
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   3225
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   2460
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   960
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   5
            Left            =   1305
            TabIndex        =   19
            Top             =   2115
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            ForeColor       =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   1290
            TabIndex        =   15
            Top             =   3225
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            ForeColor       =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   7170
            TabIndex        =   22
            Top             =   960
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            ForeColor       =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAuditPos 
            Height          =   315
            Left            =   1305
            TabIndex        =   10
            Top             =   615
            Width           =   2415
            _ExtentX        =   4260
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   1305
            TabIndex        =   11
            Top             =   960
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            ForeColor       =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAccPos 
            Height          =   315
            Left            =   1305
            TabIndex        =   18
            Top             =   1740
            Width           =   2415
            _ExtentX        =   4260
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
         Begin EMS.SmartTextBox txtSenderPos 
            Height          =   315
            Left            =   1290
            TabIndex        =   14
            Top             =   2880
            Width           =   2415
            _ExtentX        =   4260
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
         Begin EMS.SmartTextBox txtApprPos 
            Height          =   315
            Left            =   7170
            TabIndex        =   21
            Top             =   615
            Width           =   2415
            _ExtentX        =   4260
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
         Begin EMS.ComboSelect cboApprName 
            Height          =   315
            Left            =   7170
            TabIndex        =   20
            Top             =   270
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "ผู้อนุมัติ"
         End
         Begin EMS.ComboSelect cboAccName 
            Height          =   315
            Left            =   1305
            TabIndex        =   17
            Top             =   1380
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "ผู้ลงบัญชีจ่าย"
         End
         Begin EMS.ComboSelect cboAuditName 
            Height          =   315
            Left            =   1305
            TabIndex        =   9
            Top             =   270
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "ผู้ตรวจทาน"
         End
         Begin EMS.ComboSelect cboSenderName 
            Height          =   315
            Left            =   1290
            TabIndex        =   13
            Top             =   2520
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "ผู้ส่งมอบ"
         End
         Begin VB.CommandButton cmdApproveSender 
            Caption         =   "อนุมัติส่งเครื่องจักรกล"
            Height          =   375
            Left            =   8910
            TabIndex        =   24
            Top             =   3180
            Width           =   2145
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6810
            TabIndex        =   85
            Top             =   960
            Width           =   315
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   84
            Top             =   255
            Width           =   780
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   83
            Top             =   2115
            Width           =   315
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   405
            TabIndex        =   82
            Top             =   1380
            Width           =   885
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   930
            TabIndex        =   81
            Top             =   3225
            Width           =   315
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   675
            TabIndex        =   80
            Top             =   2520
            Width           =   570
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6600
            TabIndex        =   79
            Top             =   270
            Width           =   525
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   78
            Top             =   960
            Width           =   315
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   77
            Top             =   600
            Width           =   600
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   390
            TabIndex        =   76
            Top             =   1740
            Width           =   900
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   645
            TabIndex        =   75
            Top             =   2835
            Width           =   600
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6525
            TabIndex        =   74
            Top             =   615
            Width           =   600
         End
      End
      Begin VB.Frame fraRecieve 
         BackColor       =   &H00E8EFE0&
         Height          =   3825
         Left            =   1770
         TabIndex        =   86
         Top             =   2190
         Width           =   10440
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   4
            Left            =   8355
            Style           =   1  'Graphical
            TabIndex        =   114
            TabStop         =   0   'False
            Top             =   990
            Width           =   315
         End
         Begin EMS.ComboSelect cboStoreName 
            Height          =   315
            Left            =   1305
            TabIndex        =   25
            Top             =   300
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "เจ้าหน้าที่พัสดุ"
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   6
            Left            =   2460
            Style           =   1  'Graphical
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   2145
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   7
            Left            =   2460
            Style           =   1  'Graphical
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   990
            Width           =   315
         End
         Begin VB.CommandButton cmdApproveRecieve 
            Caption         =   "ตรวจรับ"
            Height          =   375
            Left            =   8910
            TabIndex        =   33
            Top             =   3180
            Width           =   2145
         End
         Begin EMS.SmartTextBox txtHeadStorePos 
            Height          =   315
            Left            =   1305
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1770
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   7
            Left            =   1305
            TabIndex        =   27
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   6
            Left            =   1305
            TabIndex        =   31
            Top             =   2145
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtStorePos 
            Height          =   315
            Left            =   1320
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   645
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.ComboSelect cboHeadStoreName 
            Height          =   315
            Left            =   1305
            TabIndex        =   29
            Top             =   1410
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "หัวหน้าพัสดุ"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   4
            Left            =   7170
            TabIndex        =   115
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            ForeColor       =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtHeadOffPos 
            Height          =   315
            Left            =   7170
            TabIndex        =   116
            Top             =   630
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.ComboSelect cboHeadOffName 
            Height          =   315
            Left            =   7170
            TabIndex        =   117
            Top             =   270
            Width           =   2415
            _ExtentX        =   4260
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
            RoleName        =   "หัวหน้าหน่วยงาน"
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หัวหน้าหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5940
            TabIndex        =   120
            Top             =   270
            Width           =   1185
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6810
            TabIndex        =   119
            Top             =   990
            Width           =   315
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6525
            TabIndex        =   118
            Top             =   645
            Width           =   600
         End
         Begin VB.Label Label40 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   330
            TabIndex        =   92
            Top             =   300
            Width           =   960
         End
         Begin VB.Label Label44 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   91
            Top             =   1410
            Width           =   810
         End
         Begin VB.Label Label43 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   90
            Top             =   2145
            Width           =   315
         End
         Begin VB.Label Label39 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   975
            TabIndex        =   89
            Top             =   990
            Width           =   315
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   88
            Top             =   645
            Width           =   600
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   87
            Top             =   1770
            Width           =   600
         End
      End
      Begin VB.Frame fraMachine 
         BackColor       =   &H00E8EFE0&
         Height          =   3945
         Left            =   -60
         TabIndex        =   98
         Top             =   2250
         Width           =   840
         Begin VB.CommandButton cmdDoh_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3210
            Style           =   1  'Graphical
            TabIndex        =   110
            TabStop         =   0   'False
            Top             =   2400
            Width           =   315
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   350
            Left            =   9905
            TabIndex        =   102
            Top             =   2400
            Width           =   1150
         End
         Begin EMS.SmartTextBox txtRemark_Receive 
            Height          =   315
            Left            =   1845
            TabIndex        =   104
            TabStop         =   0   'False
            Top             =   3345
            Width           =   7860
            _ExtentX        =   13864
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   250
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
         Begin GridEX20.GridEX grdData 
            Height          =   2205
            Left            =   120
            TabIndex        =   105
            Top             =   135
            Width           =   10905
            _ExtentX        =   19235
            _ExtentY        =   3889
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS103.frx":0000
            FormatStyle(2)  =   "frmEMSS103.frx":015C
            FormatStyle(3)  =   "frmEMSS103.frx":020C
            FormatStyle(4)  =   "frmEMSS103.frx":02C0
            FormatStyle(5)  =   "frmEMSS103.frx":0398
            FormatStyle(6)  =   "frmEMSS103.frx":0450
            FormatStyle(7)  =   "frmEMSS103.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSS103.frx":0550
         End
         Begin EMS.SmartTextBox txtRentGroupName 
            Height          =   315
            Left            =   3570
            TabIndex        =   106
            TabStop         =   0   'False
            Top             =   2370
            Width           =   6105
            _ExtentX        =   10769
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox MskDoh_id 
            Height          =   300
            Left            =   1845
            TabIndex        =   111
            Top             =   2385
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1845
            TabIndex        =   112
            Top             =   2820
            Width           =   7860
            _ExtentX        =   13864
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
         Begin VB.CommandButton cmdDelDetail 
            Caption         =   "ลบรายการ"
            Height          =   350
            Left            =   9905
            TabIndex        =   101
            Top             =   3180
            Width           =   1150
         End
         Begin VB.CommandButton cmdDetailCancel 
            Caption         =   "ยกเลิกรายการ"
            Height          =   350
            Left            =   9905
            TabIndex        =   99
            Top             =   3180
            Width           =   1150
         End
         Begin VB.CommandButton cmdDetailSave 
            Caption         =   "บันทึกรายการ"
            Height          =   350
            Left            =   9905
            TabIndex        =   103
            Top             =   2790
            Width           =   1150
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   350
            Left            =   9905
            TabIndex        =   100
            Top             =   2790
            Width           =   1150
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   255
            TabIndex        =   109
            Top             =   2385
            Width           =   1560
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเหตุของผู้โอน เช่น เหตุผลการย้าย, อุปกรณ์ติดรถ ฯลฯ"
            ForeColor       =   &H00000000&
            Height          =   615
            Left            =   255
            TabIndex        =   108
            Top             =   2670
            Width           =   1560
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเหตุของผู้รับ"
            ForeColor       =   &H00000000&
            Height          =   345
            Index           =   1
            Left            =   585
            TabIndex        =   107
            Top             =   3375
            Width           =   1230
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   60
         TabIndex        =   63
         Top             =   6300
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   3480
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   6420
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   72
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label35 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   71
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   70
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   69
            Top             =   60
            Width           =   555
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเครื่องจักรกล"
         Height          =   900
         Left            =   60
         TabIndex        =   47
         Top             =   150
         Visible         =   0   'False
         Width           =   360
         Begin EMS.SmartTextBox txtType_id 
            Height          =   315
            Left            =   1830
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   255
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtType_name 
            Height          =   315
            Left            =   2580
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   255
            Width           =   2820
            _ExtentX        =   4974
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMake_id 
            Height          =   315
            Left            =   7470
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   255
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtMake_name 
            Height          =   315
            Left            =   8220
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   255
            Width           =   2820
            _ExtentX        =   4974
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtReg 
            Height          =   315
            Left            =   7470
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   615
            Width           =   3570
            _ExtentX        =   6297
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCap_id 
            Height          =   315
            Left            =   1830
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   615
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCap_name 
            Height          =   315
            Left            =   2580
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   615
            Width           =   2820
            _ExtentX        =   4974
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   555
            TabIndex        =   58
            Top             =   255
            Width           =   1185
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยี่ห้อเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6105
            TabIndex        =   57
            Top             =   255
            Width           =   1275
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขทะเบียน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5985
            TabIndex        =   56
            Top             =   615
            Width           =   1395
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สมรรถนะเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   135
            TabIndex        =   55
            Top             =   615
            Width           =   1605
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ต้นสังกัดเครื่องจักรกล"
         Height          =   1050
         Left            =   210
         TabIndex        =   44
         Top             =   900
         Width           =   11340
         Begin VB.CommandButton cmdNew_org 
            Caption         =   "..."
            Height          =   300
            Left            =   2580
            Style           =   1  'Graphical
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   630
            Width           =   315
         End
         Begin EMS.SmartTextBox txtNew_org_name 
            Height          =   315
            Left            =   2940
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   630
            Width           =   8130
            _ExtentX        =   14340
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtOld_org_id 
            Height          =   315
            Left            =   1830
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   270
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtOld_org_name 
            Height          =   315
            Left            =   2610
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   270
            Width           =   8460
            _ExtentX        =   14923
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox MskNew_Org_id 
            Height          =   300
            Left            =   1830
            TabIndex        =   7
            Top             =   630
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เจ้าของต้นสังกัดเดิม"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   255
            TabIndex        =   61
            Top             =   270
            Width           =   1515
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ต้นสังกัดใหม่"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   795
            TabIndex        =   46
            Top             =   630
            Width           =   975
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เอกสาร"
         Height          =   810
         Left            =   210
         TabIndex        =   41
         Top             =   120
         Width           =   11340
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   8
            Left            =   6810
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   60
            Width           =   315
         End
         Begin VB.CommandButton cmdTran_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3900
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   45
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6810
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   465
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDoc_no 
            Height          =   315
            Left            =   1830
            TabIndex        =   3
            Top             =   465
            Width           =   2025
            _ExtentX        =   3572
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   5610
            TabIndex        =   5
            Top             =   465
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   8
            Left            =   5610
            TabIndex        =   1
            Top             =   60
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprNo 
            Height          =   315
            Left            =   1830
            TabIndex        =   0
            Top             =   60
            Width           =   2025
            _ExtentX        =   3572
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างถึง เลขที่อนุมัติ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   525
            TabIndex        =   121
            Top             =   60
            Width           =   1245
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ :"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   7335
            TabIndex        =   95
            Top             =   75
            Visible         =   0   'False
            Width           =   3675
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่อนุมัติ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   4800
            TabIndex        =   93
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   5070
            TabIndex        =   43
            Top             =   480
            Width           =   555
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-26"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   450
            TabIndex        =   42
            Top             =   465
            Width           =   1320
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   180
         TabIndex        =   94
         Top             =   1950
         Width           =   2925
         _ExtentX        =   5159
         _ExtentY        =   661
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
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   38
      Top             =   6720
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog exportToPdf 
      Left            =   11220
      Top             =   6120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "อนุมัติ"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6900
      TabIndex        =   97
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5520
      TabIndex        =   96
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   36
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   39
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS103"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS103"
Private Const SCREEN_ID = "EMSS103"
Private Const TITLE_NAME = "การโอนย้ายสังกัดเครื่องจักรกล"


Private Const FILE_BOOKMARK_DOCUMENT_HEADER = "document-name"
Private Const FILE_BOOKMARK_DOCUMENT_DETAIL = "document-value"

Private Const FILE_BOOKMARK_DATA_HEADER = "detail-name"
Private Const FILE_BOOKMARK_DATA_DETAIL = "detail-value"

Private Enum COL_IMPORT_HEADER
   HEADER_BOOKMARK = 0
   FILE_BUDGET_EQUIP_TYPE
   FILE_DOC_NO
   FILE_DOC_DATE
   FILE_APPR_NO
   APPROVE_DOC_DATE
   old_org_code
   new_org_code
   AUDIT_NAME
   AUDIT_POS
   AUDIT_DATE
   ACC_NAME
   ACC_POS
   ACC_DATE
   SENDER_NAME
   SENDER_POS
   SENDER_DATE
   APPROVE_NAME
   APPROVE_POS
   APPROVE_DATE
   HEAD_OFF_NAME
   HEAD_OFF_POS
   HEAD_OFF_DATE
   count
   
End Enum


Private Enum COL_IMPORT_DETAIL
   DETAIL_BOOKMARK = 0
   FILE_DOH_NO
   FILE_REMARK
   count
End Enum

Private Const CONS_DOC_DATE = 0
Private Const CONS_APPR_DATE = 8
Private Const CONS_AUDIT_DATE = 3
Private Const CONS_ACC_DATE = 5
Private Const CONS_SENDER_DATE = 1
Private Const CONS_STORE_DATE = 7
Private Const CONS_HEAD_STORE_DATE = 6
Private Const CONS_P126_APPR_DATE = 2
Private Const CONS_HEAD_OFF_DATE = 4


Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_DOH_NO = 1
Private Const CONST_COL_RENT_GROUP_NAME = 2
Private Const CONST_COL_EQ_MAKE_NAME = 3
Private Const CONST_COL_EQ_CAP_NAME = 4
Private Const CONST_COL_LICENSE_NUM = 5
Private Const CONST_COL_DOH_ID = 6
Private Const CONST_COL_REMARK = 7
Private Const CONST_COL_REMARK_RECIEVE = 8
Private Const CONST_COL_EQ_TYPE_CODE = 9
Private Const CONST_COL_EQ_MAKE_CODE = 10
Private Const CONST_COL_EQ_CAP_CODE = 11
Private Const CONST_COL_TRANS_D_ID = 12
Private Const CONST_COL_EQ_TYPE_NAME = 13
Private Const CONST_COL_RENT_GROUP_CODE = 14
Private Const CONST_COL_OWNER_ORG_ID = 15
Private Const CONST_COL_CHASSIS_NUM = 16
Private Const CONST_COL_ENGINE_CUR_NUM = 17
Private Const CONST_COL_EQ_COST = 18
Private Const CONST_COL_COUNT = 19


Private Const TRANS_STATUS_OPEN = "O" '
Private Const TRANS_STATUS_APPROVE = "Y" '
Private Const TRANS_STATUS_SEND = "S" '
Private Const TRANS_STATUS_CHECK = "C" '

Private Const SERVICE_OPTION_UPDATE = 0
Private Const SERVICE_OPTION_APPROVE = 1
Private Const SERVICE_OPTION_SEND = 2
Private Const SERVICE_OPTION_RECIEVE = 3
Private Const SERVICE_OPTION_CANCEL = 4
Private Const SERVICE_OPTION_CANCEL_APPROVE = 5
'O = จัดทำข้อมูล
'Y = อนุมัติ
's = ส่งมอบเครื่องจักรกล
'c = ตรวจรับเครื่องจักรกล
Private mFileBudgetEquipType As String
Private iModeDetail As Enum_ScrMode
Private mSCREEN_NO As String

Private msForm As String
Private msDoh_id As String

Private mArray As CgrdArray
Private mGridEX As CGridEX

Private iMode As Enum_ScrMode
Private data As Boolean

Private trans_id As String
Private BUDGET_EQUIP_TYPE As String
Private mDoc_org_id As String
Private mOld_Org_id As String
Private mNew_Org_id As String
Private mRENT_GROUP_CODE As String
Private mRENT_GROUP_NAME As String
Private mCheckDoc_id As String
Private fMenu As Boolean
Private Org_ID As String
Private org_center As String

Private mCHASSIS_NUM  As String
Private mENGINE_CUR_NUM  As String

Private mTran_Status As String

Private mDOH_NO As String
Private mEQ_TYPE_CODE As String
Private mEQ_MAKE_NAME As String
Private mEQ_CAP_NAME As String
Private mLICENSE_NUM As String
Private mDohId_ForChk As String
Private mOrgId_ForChk As String
Private mDoh_ID As String
Private mRemark As String
Private mREMARK_RECIEVE As String
Private mOWNER_ORG_ID As String

Private mEQ_MAKE_CODE As String
Private mEQ_CAP_CODE As String
Private mTRANS_D_ID As String
Private mEQ_TYPE_NAME As String
Private flagEMSS180 As Boolean
Private Doc As String
Private BudgetType As String


Public Property Let MENU(pFrom As Boolean)
   fMenu = pFrom
End Property

Public Property Let EMSS180(pFrom As Boolean)
   flagEMSS180 = pFrom
End Property

Public Property Let doc_no(pData As String)
   Doc = pData
End Property

Public Property Let pTrans_id(pData As String)
   trans_id = pData
End Property

Public Property Let BudgetEquipType(pData As String)
   BudgetType = pData
End Property

Private Sub cboAuditName_Change()
On Error GoTo ErrHandle
   txtAuditPos.Text = cboAuditName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboAuditName_Change", gErrhandler.LastErrMsg
End Sub
Private Sub cboAuditName_Click()
On Error GoTo ErrHandle
   txtAuditPos.Text = cboAuditName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboAuditName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboAccName_Change()
On Error GoTo ErrHandle
   txtAccPos.Text = cboAccName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboAccName_Change", gErrhandler.LastErrMsg
End Sub
Private Sub cboAccName_Click()
On Error GoTo ErrHandle
   txtAccPos.Text = cboAccName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboAccName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboHeadStoreName_Change()
On Error GoTo ErrHandle
   txtHeadStorePos.Text = cboHeadStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadStoreName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboHeadStoreName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboHeadStoreName_Click()
On Error GoTo ErrHandle
   txtHeadStorePos.Text = cboHeadStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadStoreName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboHeadStoreName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboSenderName_Change()
On Error GoTo ErrHandle
   txtSenderPos.Text = cboSenderName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboSenderName_Change", gErrhandler.LastErrMsg
End Sub
Private Sub cboSenderName_Click()
On Error GoTo ErrHandle
   txtSenderPos.Text = cboSenderName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboSenderName_Click", gErrhandler.LastErrMsg
End Sub
Private Sub cboApprName_Change()
On Error GoTo ErrHandle
   txtApprPos.Text = cboApprName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboApprName_Change", gErrhandler.LastErrMsg
End Sub
Private Sub cboApprName_Click()
On Error GoTo ErrHandle
   txtApprPos.Text = cboApprName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboApprName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboHeadOffName_Change()
On Error GoTo ErrHandle
   txtHeadOffPos.Text = cboHeadOffName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboHeadOffName_Change", gErrhandler.LastErrMsg
End Sub
Private Sub cboHeadOffName_Click()
On Error GoTo ErrHandle
   txtHeadOffPos.Text = cboHeadOffName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboHeadOffName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboStoreName_Change()
On Error GoTo ErrHandle
   txtStorePos.Text = cboStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Change")
   Err.Raise gErrhandler.LastErrNo, "cboStoreName_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboStoreName_Click()
On Error GoTo ErrHandle
   txtStorePos.Text = cboStoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Click")
   Err.Raise gErrhandler.LastErrNo, "cboStoreName_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeDetail = Add
   Call setButtonDetail(iModeDetail)
   Call ClearDetail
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

Private Sub ClearDetail()
On Error GoTo ErrHandle
   
   
   mDOH_NO = ""
   mRENT_GROUP_NAME = ""
   mEQ_MAKE_NAME = ""
   mEQ_CAP_NAME = ""
   mLICENSE_NUM = ""
   mOWNER_ORG_ID = ""
   mDoh_ID = ""
   
   mRENT_GROUP_CODE = ""
   mEQ_MAKE_CODE = ""
   mEQ_CAP_CODE = ""
   mTRANS_D_ID = ""
   mEQ_TYPE_NAME = ""
      
   txtRentGroupName.Text = ""
   mskDoh_id.Text = ClearMskEd(mskDoh_id)

   txtRemark.Text = ""
   txtRemark_Receive.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdApprove_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail As String
   
   sDetail = cmdApprove.Caption & " การโอนย้ายสังกัดเครื่องจักรกล"
   If MsgBox(GetMsg(Confirm_approve, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
  
   If Not ValidateApprove_DOC Then GoTo BEFORE_EXIT
   If Not Approve_DOC Then GoTo BEFORE_EXIT
   Call LoadData
   If Not ChkApprove Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprove_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdApproveRecieve_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String
   

   
   If Not ValidateApprove_RECIEVE Then GoTo BEFORE_EXIT
   
   sDetail = " " & cmdApproveRecieve.Caption
   If MsgBox(GetMsg(Confirm_approve, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
     
   If Not Approve_RECIEVE Then GoTo BEFORE_EXIT
   Call LoadData
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   Call EnableFrameReciever(False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApproveRecieve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdApproveSender_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String

   
   If Not ValidateApprove_SENDER Then GoTo BEFORE_EXIT
   
   sDetail = " " & cmdApproveSender.Caption
   If MsgBox(GetMsg(Confirm_approve, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
     
   If Not Approve_SENDER Then GoTo BEFORE_EXIT
   Call LoadData
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableFrameSender(False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApproveSender_Click")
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

Private Sub cmdDelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String
   
   sDetail = " หมายเลขเครื่องจักรกล"
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   Call RemoveDetail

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

Private Function RemoveDetail() As Boolean
On Error GoTo ErrHandle
RemoveDetail = False
   Dim i As Long
   Dim row As Long
   row = grdData.row
   Call mArray.Remove(grdData.row)
   
   For i = 0 To mArray.ItemCount
      mArray(i, CONST_COL_SEQ) = i + 1
   Next i
   
   If mArray.ItemCount <= 0 Then
      txtOld_org_id.Text = ""
      txtOld_org_name.Text = ""
      mOld_Org_id = ""
   End If
   
   
   mGridEX.Rebind
   Call ClearDetail
   If row > mArray.ItemCount Then row = mArray.ItemCount
   grdData.row = row
   Call HilightGrid
   If mArray.ItemCount <= 0 Then
      txtOld_org_id.Text = ""
      mOld_Org_id = ""
      txtOld_org_name.Text = ""
   End If
   
RemoveDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveDetail")
   Err.Raise gErrhandler.LastErrNo, "RemoveDetail", gErrhandler.LastErrMsg
End Function



Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sDetail  As String
   
   sDetail = TITLE_NAME
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearAllData
   trans_id = ""
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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

Private Sub cmdDetailCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeDetail = Ready
   Call ClearDetail
   Call setButtonDetail(iModeDetail)
   mLock.UnlockUI
   grdData.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function AddDetail() As Boolean
On Error GoTo ErrHandle
   Dim pData() As String
   AddDetail = False
   If Not GetPData(pData) Then GoTo BEFORE_EXIT
   pData(CONST_COL_DOH_NO) = Format_Machine(pData(CONST_COL_DOH_NO))
      
   mArray.Add pData
   mGridEX.Rebind
   AddDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Sub cmdDetailSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
      

   If Not AddDetail Then GoTo BEFORE_EXIT
   Call ClearDetail
   iModeDetail = Add
   Call setButtonDetail(iModeDetail)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim tmpIndex As Long
Dim MSG As String
ValidateDetail = False
   

   If Not ValidateData_Doh Then
     ' Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mDoh_ID = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หมายเลขเครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If iModeDetail = edit Then ValidateDetail = True: GoTo BEFORE_EXIT
   
   tmpIndex = grdData.row
   i = 1
   For i = i To grdData.Rowcount
      grdData.row = i
      If mDohId_ForChk = grdData.value(CONST_COL_DOH_ID + 1) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskDoh_id.enabled Then mskDoh_id.SetFocus
         GoTo BEFORE_EXIT
      End If

   Next i
      
   If mOrgId_ForChk <> mOld_Org_id Then
      MSG = "ไม่สามารถโอนย้ายเครื่องจักรกลหมายเลข " & mskDoh_id.Text & _
            " ได้ เนื่องจากศูนย์ฯต้นสังกัดเก่าทุกคัน ต้องเป็นศูนย์ฯ เดียวกัน"
      Call MsgBox(MSG, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   grdData.row = tmpIndex

   
ValidateDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function
Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   msForm = SCREEN_ID
   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      mskDoh_id.Text = frm.DOH_NO
      If Not LoadDOH Then GoTo BEFORE_EXIT
      
   End If
   Unload frm
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  If Not ValidateData_Doh Then GoTo BEFORE_EXIT
  If Not EditDetail Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If flagEMSS180 Then
      Dim frm As frmEMSS180
      Set frm = New frmEMSS180
      frm.FrmMainMenu = fMenu
      Load frm
      Call Openform_Child(frm, , True)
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

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim FileName As String
   
   FileName = SelectFileImport
   If FileName = "" Then GoTo BEFORE_EXIT
   If Not ImportFile(FileName) Then GoTo BEFORE_EXIT
  ' If MyMskDoh_idEnter Then GoTo BEFORE_EXIT
   
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdNew_org_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS138
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS138
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mNew_Org_id = frm.gORG_ID
      txtNew_org_name.Text = frm.gORG_NAME
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      MskNew_Org_id = Format_Org(sData)
   End If
   mLock.UnlockUI
   If MskNew_Org_id.enabled Then MskNew_Org_id.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNew_org_Click")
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

   Dim mVSP As SVSP
   Dim sData As clsF126
   Dim mReport As clsRptEMSF103
   Set mReport = New clsRptEMSF103
   Set sData = initF126
   
   mReport.C_FORM_NUMBER = "EMSS103"

   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
   Set mReport.SetF126 = sData
   
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hWnd, True)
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

Private Function initF126() As clsF126
On Error GoTo ErrHandle

   Dim sData As clsF126
   Dim detail As clsF126Detail
   Set sData = New clsF126
   Set detail = New clsF126Detail
   Dim i As Long
   
   Call sData.Initialize
   
   sData.setIsShowMoney = False
   sData.setDohNo = mskDoh_id.Text
   sData.setAccDate = DateDMY2YMD(mskDate(CONS_ACC_DATE).Text)
   sData.setAccName = cboAccName.Text
   sData.setApprDate = DateDMY2YMD(mskDate(CONS_P126_APPR_DATE).Text)
   sData.setApprName = cboApprName.Text
   sData.setAuditDate = DateDMY2YMD(mskDate(CONS_AUDIT_DATE).Text)
   sData.setAuditName = cboAuditName.Text
   sData.setCurrentPage = 1
   sData.setDocType = CONST_DOCTYPE_MACHINE
   sData.setDohNo = mskDoh_id.Text
   sData.setHeadOffDate = DateDMY2YMD(mskDate(CONS_HEAD_OFF_DATE).Text)
   sData.setHeadOffName = cboHeadOffName.Text
   sData.setHeadOffPos = txtHeadOffPos.Text
   sData.setHeadStoredate = DateDMY2YMD(mskDate(CONS_HEAD_STORE_DATE).Text)
   sData.setHeadStoreName = cboHeadStoreName.Text
   sData.setSenderDate = DateDMY2YMD(mskDate(CONS_SENDER_DATE).Text)
   sData.setSenderName = cboSenderName.Text
   sData.setStoreDate = DateDMY2YMD(mskDate(CONS_STORE_DATE).Text)
   sData.setStoreName = cboStoreName.Text
   sData.setIsShowMoney = True
   sData.setNewOrgCode = MskNew_Org_id.Text
   sData.setNewOrgName = txtNew_org_name.Text
   sData.setOldOrgCode = txtOld_org_id.Text
   sData.setOldOrgName = txtOld_org_name.Text
   sData.setDocNo = txtDoc_NO.Text
   sData.setDocDate = DateDMY2YMD(mskDate(CONS_DOC_DATE).Text)
   sData.IsMachine = True
   
   For i = 1 To mArray.ItemCount
      Set detail = New clsF126Detail
      detail.setUnit = "คัน/เครื่อง"
      detail.setMakeCode = mArray(i, CONST_COL_EQ_MAKE_CODE)
      detail.setDOHCode = mArray(i, CONST_COL_DOH_NO)
      detail.GroupName = mArray(i, CONST_COL_EQ_TYPE_NAME)
      detail.MakeName = mArray(i, CONST_COL_EQ_MAKE_NAME)
      detail.LicenseNum = mArray(i, CONST_COL_LICENSE_NUM)
      detail.ChassisNum = mArray(i, CONST_COL_CHASSIS_NUM)
      detail.EngineNum = mArray(i, CONST_COL_ENGINE_CUR_NUM)
      detail.setAmount = mArray(i, CONST_COL_EQ_COST)
      detail.Remark = mArray(i, CONST_COL_REMARK)
      detail.setItemCount = 1
      Call sData.AddDetail(detail)
   Next i
   

   Set initF126 = sData
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initF126")
   Err.Raise gErrhandler.LastErrNo, "initF126", gErrhandler.LastErrMsg
End Function


Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not cmdSaveClick Then GoTo BEFORE_EXIT
      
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
Private Function cmdSaveClick() As Boolean
On Error GoTo ErrHandle

   cmdSaveClick = False
   
   If Not ValidateData Then GoTo BEFORE_EXIT
      
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      mCheckDoc_id = ""
   End If

   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If Not LoadData Then iMode = initial: GoTo BEFORE_EXIT
   If Not ChkApprove Then GoTo BEFORE_EXIT
   cmdSaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveClick")
   Err.Raise gErrhandler.LastErrNo, "cmdSaveClick", gErrhandler.LastErrMsg
End Function
Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   msForm = SCREEN_ID
   Call MyCmdDoc_noClick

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

Private Sub cmdTran_id_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   msForm = SCREEN_ID

   Call MyCmdDoc_noClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTran_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyCmdDoc_noClick() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS132

   Set frm = New frmEMSS132
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.gApprNo) = "" Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      txtApprNo.Text = frm.gApprNo
      mOld_Org_id = frm.gOldOrgId
      mNew_Org_id = frm.gNewOrgId
      trans_id = frm.gTransId
      If Not LoadData Then
         iMode = initial
         Call ClearAllData
         mLock.UnlockUI
         If txtApprNo.enabled Then txtApprNo.SetFocus
      Else
         mLock.UnlockUI
         If txtApprNo.enabled Then txtApprNo.SetFocus
         iMode = Ready
      End If
   Else
      mLock.UnlockUI
      If txtApprNo.enabled Then txtApprNo.SetFocus
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDoc_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function
Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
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

   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdTran_id.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdDelete.tag = "DELETE"
   cmdApprove.tag = "APPROVE"
   cmdApproveSender.tag = "SEND"
   cmdApproveRecieve.tag = "RECIEVE"
   cmdImport.tag = "IMPORT"
   Call InitForm_Style(Me, True, True, True)
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_id.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDoh_id.Mask = gConstMachineMask8
   End If
   
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Org_ID = gUser.Org_ID
   org_center = gUser.org_center
      
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
'   mskDate.Mask = ##/##/####
'   msk
   MskNew_Org_id.Mask = gConstOrg
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType

   cmdDate(CONS_DOC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_APPR_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_AUDIT_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_ACC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_SENDER_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_STORE_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_HEAD_STORE_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_P126_APPR_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CONS_HEAD_OFF_DATE).Picture = LoadResPicture("CALENDAR", 0)
   
   Call loadGOfficer
   Call SetTab
   
   If flagEMSS180 Then
   
      txtDoc_NO.Text = Doc
      BUDGET_EQUIP_TYPE = BudgetType
      gCurrBudgetEquipType = BudgetType
      If Not LoadData Then
         iMode = initial
         Call ClearAllData
         mLock.UnlockUI
         'If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
      Else
         mLock.UnlockUI
         'If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
         iMode = Ready
      End If
   
      Call SetMode(Me, iMode)
      Call SetButton(iMode)

'      cmdAdd.Visible = False
'      cmdSearch.Visible = False
'      MskDoh_id.Mask = gConstMachineMask9
   End If
   
   'If Not ChkApprove Then GoTo BEFORE_EXIT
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

Private Sub loadGOfficer()
On Error GoTo ErrHandle
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   Dim ctrl As control
 
   For Each ctrl In Me.Controls
      If TypeOf ctrl Is ComboSelect Then
         ctrl.Clone = gCboOfficer
         ctrl.LockLevel = cbsOffice
      End If
   Next ctrl
   
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadGOfficer")
   Err.Raise gErrhandler.LastErrNo, "loadGOfficer", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   Call ClearField
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mCheckDoc_id = ""
   trans_id = ""

   cmdApprove.enabled = False
   cmdApproveSender.enabled = False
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      Call ClearField
      iMode = initial
   ElseIf iMode = edit Then
      txtDoc_NO.Text = mCheckDoc_id
      mCheckDoc_id = ""
      Call ClearFieldNonHeader
      If Not LoadData Then iMode = initial: GoTo BEFORE_EXIT
      iMode = Ready
   Else
      
      iMode = Ready
   End If
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableFrameReciever(False)
   Call EnableFrameSender(False)
   mLock.UnlockUI
   If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
   

   
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mCheckDoc_id = Trim$(txtApprNo.Text)
   iMode = edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mLock.UnlockUI
   If txtApprNo.enabled Then txtApprNo.SetFocus


   
   If mOld_Org_id = gUser.Org_ID Then
      If Trim$(cboAccName.Text) & Trim$(cboApprName.Text) _
          & Trim$(cboAuditName.Text) & Trim$(cboSenderName.Text) = "" Then
         Call GetLastTransOrg
      End If
   ElseIf mNew_Org_id = gUser.Org_ID Then
      If Trim$(cboStoreName.Text) & Trim$(cboHeadStoreName.Text) & Trim$(cboHeadOffName.Text) = "" Then
         Call GetLastTransOrg
      End If
   End If
   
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
Public Sub Show_DataTran()
On Error GoTo ErrHandle
   
   msForm = ""
   msDoh_id = frmEMSS128.sDOH_ID
   
   mskDoh_id.Mask = ""
   mskDoh_id.Text = ""
   If Len(msDoh_id) > 16 Then
       mskDoh_id.Mask = Format(mskDoh_id.Text, "##-#####-####-##-#")
   Else
      mskDoh_id.Mask = Format(mskDoh_id.Text, "##-#####-####-##")
   End If
   
   mskDoh_id.Text = msDoh_id
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Show_DataTran")
   Err.Raise gErrhandler.LastErrNo, "Show_DataTran", gErrhandler.LastErrMsg
End Sub

Property Get sForm() As String
On Error GoTo ErrHandle
   sForm = msForm
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_sForm")
   Err.Raise gErrhandler.LastErrNo, "PropGet_sForm", gErrhandler.LastErrMsg
End Property

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mArray = Nothing
   Set mGridEX = Nothing
   Set frmEMSS103 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สมรรถนะเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK_RECIEVE", 2, jgexAlignCenter, , , False)
  
   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONST_COL_COUNT)

   Call mGridEX.InitObject(grdData, mArray, , False)
    
   grdData.Columns(CONST_COL_SEQ + 1).Width = 615
   grdData.Columns(CONST_COL_DOH_NO + 1).Width = 1770
   grdData.Columns(CONST_COL_RENT_GROUP_NAME + 1).Width = 2565
   grdData.Columns(CONST_COL_EQ_MAKE_NAME + 1).Width = 1575
   grdData.Columns(CONST_COL_EQ_CAP_NAME + 1).Width = 2775
   grdData.Columns(CONST_COL_LICENSE_NUM + 1).Width = 1485
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub HilightGrid()
On Error GoTo ErrHandle

   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   mDOH_NO = grdData.value(CONST_COL_DOH_NO + 1)
   mRENT_GROUP_NAME = grdData.value(CONST_COL_RENT_GROUP_NAME + 1)
   mEQ_MAKE_NAME = grdData.value(CONST_COL_EQ_MAKE_NAME + 1)
   mEQ_CAP_NAME = grdData.value(CONST_COL_EQ_CAP_NAME + 1)
   mLICENSE_NUM = grdData.value(CONST_COL_LICENSE_NUM + 1)
   mDoh_ID = grdData.value(CONST_COL_DOH_ID + 1)
   txtRemark.Text = grdData.value(CONST_COL_REMARK + 1)
   txtRemark_Receive.Text = grdData.value(CONST_COL_REMARK_RECIEVE + 1)
   txtRentGroupName.Text = mRENT_GROUP_NAME
   mskDoh_id.Text = mDOH_NO

   
BEFORE_EXIT:

   If mArray.ItemCount <= 0 Then
      cmdEditDetail.enabled = False
      cmdDelDetail.enabled = False
   End If
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid", gErrhandler.LastErrMsg
End Sub
Private Sub grdData_Click()
On Error GoTo ErrHandle

   If iModeDetail = Add Or iModeDetail = edit Then GoTo BEFORE_EXIT
   If grdData.Rowcount <> 1 Then GoTo BEFORE_EXIT
   
   Call HilightGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_GotFocus()
On Error GoTo ErrHandle
   If iModeDetail = Add Or iModeDetail = edit Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   Call HilightGrid


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If iModeDetail = Add Or iModeDetail = edit Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   Call HilightGrid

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

   Call SetHighLightMaskEdBox(mskDate(Index))
End Sub

Private Sub MskDoh_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iModeDetail <> Add Then GoTo BEFORE_EXIT
   mDoh_ID = ""
   mRENT_GROUP_NAME = ""
   mEQ_TYPE_CODE = ""
   mEQ_MAKE_NAME = ""
   mEQ_CAP_NAME = ""
   mLICENSE_NUM = ""
   mOWNER_ORG_ID = ""
   mRemark = ""
   mREMARK_RECIEVE = ""
   mDohId_ForChk = ""
   mOrgId_ForChk = ""
   txtRentGroupName.Text = ""
     
   mCHASSIS_NUM = ""
   mENGINE_CUR_NUM = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDoh_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDoh_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskDoh_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskDoh_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

   If KeyCode = 13 Then
      If Not GetDataintoMskDoh_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDoh_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function GetDataintoMskDoh_id() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   GetDataintoMskDoh_id = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If mskDoh_id.Text = sFormat Then
      Call ClearAllData2
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   
   If Not LoadDOH() Then
      mLock.UnlockUI: If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   mLock.UnlockUI
   If mskDoh_id.enabled Then mskDoh_id.SetFocus
   GetDataintoMskDoh_id = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintoMskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "GetDataintoMskDoh_id", gErrhandler.LastErrMsg
End Function
Private Sub MskNew_Org_id_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtNew_org_name.Text = ""
   mNew_Org_id = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskNew_Org_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskNew_Org_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskNew_Org_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskNew_Org_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskNew_Org_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskNew_Org_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

   If KeyCode = 13 Then
      If MskNew_Org_id = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(MskNew_Org_id, , Label8(0).Caption) Then mLock.UnlockUI: If MskNew_Org_id.enabled Then MskNew_Org_id.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg Then mLock.UnlockUI: If MskNew_Org_id.enabled Then MskNew_Org_id.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskNew_Org_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case 0
         fraMachine.Visible = True
         fraSender.Visible = False
         fraRecieve.Visible = False
      Case 1
         fraRecieve.Visible = False
         fraSender.Visible = True
         fraMachine.Visible = False
      Case 2
         fraRecieve.Visible = True
         fraSender.Visible = False
         fraMachine.Visible = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtApprNo_Change()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> Ready Then GoTo BEFORE_EXIT

   
   iMode = initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearFieldNonHeader
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtApprNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtApprNo_KeyPress(KeyAscii As Integer)
'On Error GoTo ErrHandle
'Dim temp As String
'
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'   If iMode = Add Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If KeyAscii = 13 Then
'      If Trim$(txtApprNo.Text) = "" Then
'            DATA = False
'            iMode = Initial
'            Call SetMode(Me, iMode)
'            Call SetButton(iMode)
'            Call ClearField
'            mLock.UnlockUI
'            If txtApprNo.enabled Then txtApprNo.SetFocus
'            GoTo BEFORE_EXIT
'      Else
'         If Not CheckKeyPress_Permission(cmdTran_id.tag, KeyAscii) Then GoTo BEFORE_EXIT
'         If Not LoadData() Then
'            'ChkApprove
'            temp = txtApprNo.Text
'            DATA = False
'            iMode = Initial
'            Call SetMode(Me, iMode)
'            Call SetButton(iMode)
'            Call ClearField
'            txtApprNo.Text = temp
'            mLock.UnlockUI
'            If txtApprNo.enabled Then txtApprNo.SetFocus
'            GoTo BEFORE_EXIT
'         Else
'            DATA = True
'            iMode = Ready
'            Call SetMode(Me, iMode)
'            Call SetButton(iMode)
'         End If
'      End If
'   End If
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtApprNo_KeyPress")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub txtDoc_NO_Change()
'On Error GoTo ErrHandle
'Dim sData As String
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If iMode <> Ready Then GoTo BEFORE_EXIT
'
'
'   iMode = Initial
'   Call SetMode(Me, iMode)
'   Call SetButton(iMode)
'   Call ClearFieldNonHeader
'
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDoc_NO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_KeyPress(KeyAscii As Integer)
'On Error GoTo ErrHandle
'Dim temp As String
'
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'   If iMode = Add Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If KeyAscii = 13 Then
'      If Trim$(txtDoc_no.Text) = "" Then
'            data = False
'            iMode = Initial
'            Call SetMode(Me, iMode)
'            Call SetButton(iMode)
'            Call ClearField
'            mLock.UnlockUI
'            If txtDoc_no.enabled Then txtDoc_no.SetFocus
'            GoTo BEFORE_EXIT
'      Else
'         If Not CheckKeyPress_Permission(cmdTran_id.tag, KeyAscii) Then GoTo BEFORE_EXIT
'         If Not LoadData() Then
'            'ChkApprove
'            temp = txtDoc_no.Text
'            data = False
'            iMode = Initial
'            Call SetMode(Me, iMode)
'            Call SetButton(iMode)
'            Call ClearField
'            txtDoc_no.Text = temp
'            mLock.UnlockUI
'            If txtDoc_no.enabled Then txtDoc_no.SetFocus
'            GoTo BEFORE_EXIT
'         Else
'            data = True
'            iMode = Ready
'            Call SetMode(Me, iMode)
'            Call SetButton(iMode)
'         End If
'      End If
'   End If
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_KeyPress")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               txtRemark.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               If obj.name = mskDate(CONS_DOC_DATE).name Then
                  cmdDate(obj.Index) = False
               ElseIf obj.name = mskDoh_id.name Then
                  obj.Text = ClearMskEd(obj)
                  obj.tag = ""
               ElseIf obj.name = MskNew_Org_id.name Then
                  obj.Text = gConstOrgFormat
                  mNew_Org_id = ""
               End If
            End If
         Next obj
         txtNew_org_name.enabled = False
         
         txtApprNo.Locked = True
         
         cmdTran_id.enabled = cBoolTag(cmdTran_id.tag)
         cmdDoh_id.enabled = False
         cmdDate(0).enabled = False
         cmdDate(CONS_APPR_DATE).enabled = False
         
         txtDoc_NO.Locked = True
         
         cmdNew_org.enabled = False
         cmdApprove.enabled = True And cBoolTag(cmdApprove.tag)
         cmdApproveRecieve.enabled = False
         cmdApproveSender.enabled = False
         iModeDetail = initial
         cmdImport.Visible = cBoolTag(cmdImport)
         cmdApprove.Visible = False
         txtDoc_NO.Locked = True
      Case Add
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name <> txtNew_org_name.name Then
                  obj.enabled = True
               End If
               txtRemark.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               If obj.name = mskDate(CONS_DOC_DATE).name Then
                  obj.Text = "__/__/____"
                  cmdDate(obj.Index) = True
               ElseIf obj.name = mskDoh_id.name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     obj.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     obj.Text = gConstMachineFormat8
                  End If
                  obj.tag = ""
               ElseIf obj.name = MskNew_Org_id.name Then
                  obj.Text = gConstOrgFormat
                  mNew_Org_id = ""
               End If
            End If
         Next obj
         cmdDoh_id.enabled = True
         cmdTran_id.enabled = False
         cmdApprove.enabled = False
         txtApprNo.Locked = False
         If txtApprNo.enabled And txtApprNo.Visible Then
            mLock.UnlockUI
            If txtApprNo.enabled Then txtApprNo.SetFocus
         End If
         cmdApproveRecieve.enabled = False
         cmdApproveSender.enabled = False
         iModeDetail = Ready
         cmdNew_org.enabled = True
         cmdImport.Visible = False
         cmdApprove.Visible = False
         txtDoc_NO.Locked = False
      Case edit
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name <> txtNew_org_name.name Then
                  obj.Locked = False
               End If
               
            End If
            
            If TypeOf obj Is MaskEdBox Then
               If obj.name = mskDate(CONS_DOC_DATE).name Then
                  cmdDate(obj.Index) = True
                  obj.enabled = True
               Else
                  obj.enabled = False
               End If
            End If
'           If TypeOf obj Is ComboSelect Then
'              obj.enabled = True
'           End If
         Next obj
         
         cmdTran_id.enabled = False
         cmdDoh_id.enabled = False
         
         cmdDate(0).enabled = True
         txtDoc_NO.Locked = True
         cmdDate(CONS_APPR_DATE).enabled = True
         mskDate(CONS_DOC_DATE).enabled = True
         mskDate(CONS_APPR_DATE).enabled = True
         
         cmdNew_org.enabled = False
         cmdApprove.enabled = False
         cmdApproveRecieve.enabled = True And cBoolTag(cmdApproveRecieve.tag)
         cmdApproveSender.enabled = True And cBoolTag(cmdApproveSender.tag)
         iModeDetail = Ready
         txtApprNo.Locked = True
         cmdImport.Visible = False
         cmdApprove.Visible = False
         'txtDoc_NO.Locked = False
      Case Ready
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.name <> txtNew_org_name.name Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               If obj.name = mskDate(0).name Then
                  cmdDate(obj.Index) = False
               End If
            End If

         Next obj
         txtRemark.Locked = True
         txtApprNo.Locked = True
         cmdTran_id.enabled = cBoolTag(cmdTran_id.tag)
         cmdDoh_id.enabled = False
         cmdDate(0).enabled = False
         cmdDate(CONS_APPR_DATE).enabled = False
         txtDoc_NO.Locked = True
         cmdNew_org.enabled = False
         cmdApprove.enabled = True And cBoolTag(cmdApprove.tag)
         cmdApproveRecieve.enabled = False
         cmdApproveSender.enabled = False
         cmdImport.Visible = cBoolTag(cmdImport)
         cmdApprove.Visible = True
         iModeDetail = initial
         txtDoc_NO.Locked = True
   End Select
   
   Call setButtonDetail(iModeDetail)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub


Private Sub setButtonDetail(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case p_iActMode
      Case initial
         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDelDetail.enabled = False
         
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         mskDoh_id.enabled = False
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         mskDate(CONS_ACC_DATE).enabled = False
         mskDate(CONS_AUDIT_DATE).enabled = False
         
         mskDate(CONS_HEAD_OFF_DATE).enabled = False
         mskDate(CONS_SENDER_DATE).enabled = False
         mskDate(CONS_STORE_DATE).enabled = False
         mskDate(CONS_HEAD_STORE_DATE).enabled = False
         cmdDate(CONS_ACC_DATE).enabled = False
         cmdDate(CONS_AUDIT_DATE).enabled = False
         cmdDate(CONS_HEAD_OFF_DATE).enabled = False
         cmdDate(CONS_SENDER_DATE).enabled = False
         cmdDate(CONS_STORE_DATE).enabled = False
         cmdDate(CONS_HEAD_STORE_DATE).enabled = False
         cmdDate(CONS_P126_APPR_DATE).enabled = False
         
         cboAccName.enabled = False
         cboApprName.enabled = False
         cboAuditName.enabled = False
         cboHeadOffName.enabled = False
         cboHeadStoreName.enabled = False
         cboSenderName.enabled = False
         cboStoreName.enabled = False
         cboAccName.Locked = True
         cboApprName.Locked = True
         cboAuditName.Locked = True
         cboHeadOffName.Locked = True
         cboHeadStoreName.Locked = True
         cboSenderName.Locked = True
         cboStoreName.Locked = True
         
         
         txtAccPos.enabled = False
         txtApprPos.enabled = False
         txtAuditPos.enabled = False
         txtHeadOffPos.enabled = False
         txtHeadStorePos.enabled = False
         txtSenderPos.enabled = False
         txtStorePos.enabled = False
         
         txtAccPos.Locked = True
         txtApprPos.Locked = True
         txtAuditPos.Locked = True
         txtHeadOffPos.Locked = True
         txtHeadStorePos.Locked = True
         txtSenderPos.Locked = True
         txtStorePos.Locked = True
         
         cmdDoh_id.enabled = False

         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         grdData.enabled = True
         
         
      Case Add
         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDelDetail.enabled = False
         
         cmdEditDetail.Visible = False
         cmdDelDetail.Visible = False
         
         cmdDetailCancel.Visible = True
         cmdDetailSave.Visible = True
         
 
         mskDoh_id.enabled = True
         
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         
         mskDate(CONS_ACC_DATE).enabled = True
         mskDate(CONS_AUDIT_DATE).enabled = True
         mskDate(CONS_HEAD_OFF_DATE).enabled = True
         mskDate(CONS_SENDER_DATE).enabled = True
         mskDate(CONS_STORE_DATE).enabled = True
         mskDate(CONS_HEAD_STORE_DATE).enabled = True
         mskDate(CONS_P126_APPR_DATE).enabled = False
         
         cmdDate(CONS_ACC_DATE).enabled = True
         cmdDate(CONS_AUDIT_DATE).enabled = True
         cmdDate(CONS_HEAD_OFF_DATE).enabled = True
         cmdDate(CONS_SENDER_DATE).enabled = True
         cmdDate(CONS_STORE_DATE).enabled = True
         cmdDate(CONS_HEAD_STORE_DATE).enabled = True

         cboAccName.Locked = False
         cboApprName.Locked = False
         cboAuditName.Locked = False
         cboHeadOffName.Locked = False
         cboHeadStoreName.Locked = False
         cboSenderName.Locked = False
         cboStoreName.Locked = False
         
                  
         txtAccPos.enabled = True
         txtApprPos.enabled = True
         txtAuditPos.enabled = True
         txtHeadOffPos.enabled = True
         txtHeadStorePos.enabled = True
         txtSenderPos.enabled = True
         txtStorePos.enabled = True


         txtRemark.Locked = False
         txtRemark_Receive.Locked = False
         
         cmdDoh_id.enabled = True
         grdData.enabled = False
     Case edit
         cmdAddDetail.enabled = True
         cmdEditDetail.enabled = True
         cmdDelDetail.enabled = True
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         mskDoh_id.enabled = True
         
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         
         mskDate(CONS_ACC_DATE).enabled = True
         mskDate(CONS_AUDIT_DATE).enabled = True
         mskDate(CONS_HEAD_OFF_DATE).enabled = True
         mskDate(CONS_SENDER_DATE).enabled = True
         mskDate(CONS_STORE_DATE).enabled = True
         mskDate(CONS_HEAD_STORE_DATE).enabled = True
         
         cmdDate(CONS_ACC_DATE).enabled = True
         cmdDate(CONS_AUDIT_DATE).enabled = True
         cmdDate(CONS_HEAD_OFF_DATE).enabled = True
         cmdDate(CONS_SENDER_DATE).enabled = True
         cmdDate(CONS_STORE_DATE).enabled = True
         cmdDate(CONS_HEAD_STORE_DATE).enabled = True
         
         cboAccName.enabled = True
         cboApprName.enabled = True
         cboAuditName.enabled = True
         cboHeadOffName.enabled = True
         cboHeadStoreName.enabled = True
         cboSenderName.enabled = True
         cboStoreName.enabled = True
                  
         txtAccPos.enabled = True
         txtApprPos.enabled = True
         txtAuditPos.enabled = True
         txtHeadOffPos.enabled = True
         txtHeadStorePos.enabled = True
         txtSenderPos.enabled = True
         txtStorePos.enabled = True
       
         

         txtRemark.Locked = False
      
         txtRemark_Receive.Locked = False
         
         cmdDoh_id.enabled = True
         grdData.enabled = False
     Case Ready
         cmdAddDetail.enabled = True
         
         If grdData.Rowcount > 0 Then
            cmdEditDetail.enabled = True
            cmdDelDetail.enabled = True
         Else
            cmdEditDetail.enabled = False
            cmdDelDetail.enabled = False
         End If
         
         cmdEditDetail.Visible = True
         cmdDelDetail.Visible = True
         
         cmdDetailCancel.Visible = False
         cmdDetailSave.Visible = False
         
         mskDoh_id.enabled = False
         txtRemark.Locked = True
         txtRemark_Receive.Locked = True
         
         mskDate(CONS_ACC_DATE).enabled = False
         mskDate(CONS_AUDIT_DATE).enabled = False
         mskDate(CONS_P126_APPR_DATE).enabled = False
         
         mskDate(CONS_HEAD_OFF_DATE).enabled = False
         mskDate(CONS_SENDER_DATE).enabled = False
         mskDate(CONS_STORE_DATE).enabled = False
         mskDate(CONS_HEAD_STORE_DATE).enabled = False
         
         cmdDate(CONS_ACC_DATE).enabled = False
         cmdDate(CONS_AUDIT_DATE).enabled = False
         cmdDate(CONS_HEAD_OFF_DATE).enabled = False
         cmdDate(CONS_SENDER_DATE).enabled = False
         cmdDate(CONS_STORE_DATE).enabled = False
         cmdDate(CONS_HEAD_STORE_DATE).enabled = False
         cmdDate(CONS_P126_APPR_DATE).enabled = False
         
         cboAccName.enabled = True
         cboApprName.enabled = True
         cboAuditName.enabled = True
         cboHeadOffName.enabled = True
         cboHeadStoreName.enabled = True
         cboSenderName.enabled = True
         cboStoreName.enabled = True
         
         txtAccPos.enabled = True
         txtApprPos.enabled = True
         txtAuditPos.enabled = True
         txtHeadOffPos.enabled = True
         txtHeadStorePos.enabled = True
         txtSenderPos.enabled = True
         txtStorePos.enabled = True
       
         cmdDoh_id.enabled = False
         mskDoh_id.enabled = False
         grdData.enabled = True
         cmdSave.enabled = True
         cmdCancel.enabled = True
   End Select
   Call ChkApprove
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setButtonDetail")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
   txtApprNo.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Function ClearFieldNonHeader()
On Error GoTo ErrHandle
Dim obj As control
   
   mTran_Status = ""
   lblStatus.Caption = ""
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.name <> txtApprNo.name Then obj.Text = ""
      End If
      If (TypeOf obj Is ComboSelect) Then
            obj.TextStamp ("")
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
      If TypeOf obj Is ComboSelect Then
         obj.listindex = -1
      End If
      
   Next obj
   'trans_id = ""
   mDoh_ID = ""
   mOld_Org_id = "": mNew_Org_id = ""
   mDoc_org_id = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldNonHeader")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldNonHeader", gErrhandler.LastErrMsg
End Function
Private Sub ClearAllData()
On Error GoTo ErrHandle
   Call ClearFieldNonHeader
   txtApprNo.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearAllData2()
On Error GoTo ErrHandle
Dim obj As control
   
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.name <> txtDoc_NO.name And obj.name <> txtNew_org_name.name Then
               obj.Text = ""
            End If
         ElseIf (TypeOf obj Is MaskEdBox) Then
            obj.Text = ClearMskEd(obj)
         End If
         
      Next obj
      mOld_Org_id = ""
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAllData2")
   Err.Raise gErrhandler.LastErrNo, "ClearAllData2", gErrhandler.LastErrMsg
End Sub



Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String
Dim aData(1) As String
Dim cls As clsPipeData
Dim i As Long
LoadData = False
   
'   sID = Trim$(txtDoc_no.Text)
   sID = Trim$(txtApprNo.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_ID", trans_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_NO", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NEW_ORG_ID", mNew_Org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OLD_ORG_ID", mOld_Org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "E1_GetTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label1(0).Caption) Then GoTo BEFORE_EXIT

   'Output Data
   mDoc_org_id = ""
   mOld_Org_id = ""
   mNew_Org_id = ""
   trans_id = gSaSc.SASDGetValue(rcode, "TRANS_ID")
   mskDoh_id.Text = Format_Machine(gSaSc.SASDGetValue(rcode, "DOH_NO"))
   txtApprNo.Text = gSaSc.SASDGetValue(rcode, "APPR_NO")
   If gSaSc.SASDGetValue(rcode, "DOC_DATE") <> "" Then mskDate(CONS_DOC_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
   txtDoc_NO.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
   txtRemark.Text = gSaSc.SASDGetValue(rcode, "REMARK")
   mOld_Org_id = gSaSc.SASDGetValue(rcode, "OLD_ORG_ID")
   mDoc_org_id = gSaSc.SASDGetValue(rcode, "DOC_ORG_ID")
   txtOld_org_id.Text = gSaSc.SASDGetValue(rcode, "OLD_ORG_CODE")

   mNew_Org_id = gSaSc.SASDGetValue(rcode, "NEW_ORG_ID")
   txtOld_org_name.Text = gSaSc.SASDGetValue(rcode, "OLD_ORG_NAME")
   MskNew_Org_id.Text = gSaSc.SASDGetValue(rcode, "NEW_ORG_CODE")
   txtNew_org_name.Text = gSaSc.SASDGetValue(rcode, "NEW_ORG_NAME")
   txtType_id.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_CODE")
   txtType_name.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtMake_id.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_CODE")
   txtMake_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   txtCap_id.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_CODE")
   txtCap_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   txtReg.Text = gSaSc.SASDGetValue(rcode, "LICENSE_NUM")
   
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   If gSaSc.SASDGetValue(rcode, "APPR_DATE") <> "" Then
      mskDate(CONS_APPR_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "APPR_DATE"))
   End If
   
   mTran_Status = gSaSc.SASDGetValue(rcode, "TRANS_STATUS")

   
   cboAuditName.TextStamp (gSaSc.SASDGetValue(rcode, "P126_AUDIT_NAME"))
   txtAuditPos.Text = gSaSc.SASDGetValue(rcode, "P126_AUDIT_POS")
   If gSaSc.SASDGetValue(rcode, "P126_AUDIT_DATE") <> "" Then
      mskDate(CONS_AUDIT_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_AUDIT_DATE"))
   End If

   cboAccName.TextStamp (gSaSc.SASDGetValue(rcode, "P126_ACC_NAME"))
   txtAccPos.Text = gSaSc.SASDGetValue(rcode, "P126_ACC_POS")
   If gSaSc.SASDGetValue(rcode, "P126_ACC_DATE") <> "" Then
      mskDate(CONS_ACC_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_ACC_DATE"))
   End If
   
   cboSenderName.TextStamp (gSaSc.SASDGetValue(rcode, "P126_SENDER_NAME"))
   txtSenderPos.Text = gSaSc.SASDGetValue(rcode, "P126_SENDER_POS")
   If gSaSc.SASDGetValue(rcode, "P126_SENDER_DATE") <> "" Then
      mskDate(CONS_SENDER_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_SENDER_DATE"))
   End If

   cboStoreName.TextStamp (gSaSc.SASDGetValue(rcode, "P126_STORE_NAME"))
   txtStorePos.Text = gSaSc.SASDGetValue(rcode, "P126_STORE_POS")
   If gSaSc.SASDGetValue(rcode, "P126_STORE_DATE") <> "" Then
      mskDate(CONS_STORE_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_STORE_DATE"))
   End If
   
   cboHeadStoreName.TextStamp (gSaSc.SASDGetValue(rcode, "P126_HEAD_STORE_NAME"))
   txtHeadStorePos.Text = gSaSc.SASDGetValue(rcode, "P126_HEAD_STORE_POS")
   If gSaSc.SASDGetValue(rcode, "P126_HEAD_STORE_DATE") <> "" Then
      mskDate(CONS_HEAD_STORE_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_HEAD_STORE_DATE"))
   End If
   
   cboApprName.TextStamp (gSaSc.SASDGetValue(rcode, "P126_APPR_NAME"))
   txtApprPos.Text = gSaSc.SASDGetValue(rcode, "P126_APPR_POS")
   If gSaSc.SASDGetValue(rcode, "P126_APPR_DATE") <> "" Then
      mskDate(CONS_P126_APPR_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_APPR_DATE"))
   End If
   
   cboHeadOffName.TextStamp (gSaSc.SASDGetValue(rcode, "P126_HEAD_OFF_NAME"))
   txtHeadOffPos.Text = gSaSc.SASDGetValue(rcode, "P126_HEAD_OFF_POS")
   If gSaSc.SASDGetValue(rcode, "P126_HEAD_OFF_DATE") <> "" Then
      mskDate(CONS_HEAD_OFF_DATE).Text = ThaiDate(gSaSc.SASDGetValue(rcode, "P126_HEAD_OFF_DATE"))
   End If
   
   msDoh_id = gSaSc.SASDGetValue(rcode, "DOH_ID")
   
   
   mRENT_GROUP_CODE = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE")
   mRENT_GROUP_NAME = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear

   Call cls.SetValue(CONST_COL_TRANS_D_ID, "TRANS_D_ID")
   Call cls.SetValue(CONST_COL_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONST_COL_DOH_NO, "DOH_NO")
   Call cls.SetValue(CONST_COL_REMARK, "REMARK")
   Call cls.SetValue(CONST_COL_REMARK_RECIEVE, "CAUSE_REC")
   Call cls.SetValue(CONST_COL_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_COL_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(CONST_COL_EQ_MAKE_CODE, "EQ_MAKE_CODE")
   Call cls.SetValue(CONST_COL_EQ_MAKE_NAME, "EQ_MAKE_NAME")
   Call cls.SetValue(CONST_COL_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_COL_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(CONST_COL_LICENSE_NUM, "LICENSE_NUM")
   Call cls.SetValue(CONST_COL_EQ_CAP_CODE, "EQ_CAP_CODE")
   Call cls.SetValue(CONST_COL_EQ_CAP_NAME, "EQ_CAP_NAME")
   Call cls.SetValue(CONST_COL_ENGINE_CUR_NUM, "ENGINE_CUR_NUM")
   Call cls.SetValue(CONST_COL_CHASSIS_NUM, "CHASSIS_NUM")
   Call cls.SetValue(CONST_COL_EQ_COST, "COST")

   ReDim pData(0 To CONST_COL_COUNT) As String
   
   For i = 1 To Rowcount
      pData(CONST_COL_SEQ) = i
      pData(CONST_COL_TRANS_D_ID) = cls.GetValue(CONST_COL_TRANS_D_ID)
      pData(CONST_COL_DOH_ID) = cls.GetValue(CONST_COL_DOH_ID)
      pData(CONST_COL_DOH_NO) = Format_Machine(cls.GetValue(CONST_COL_DOH_NO))
      pData(CONST_COL_REMARK) = cls.GetValue(CONST_COL_REMARK)
      pData(CONST_COL_REMARK_RECIEVE) = cls.GetValue(CONST_COL_REMARK_RECIEVE)
      pData(CONST_COL_EQ_TYPE_CODE) = cls.GetValue(CONST_COL_EQ_TYPE_CODE)
      pData(CONST_COL_EQ_TYPE_NAME) = cls.GetValue(CONST_COL_EQ_TYPE_NAME)
      pData(CONST_COL_EQ_MAKE_CODE) = cls.GetValue(CONST_COL_EQ_MAKE_CODE)
      pData(CONST_COL_EQ_MAKE_NAME) = cls.GetValue(CONST_COL_EQ_MAKE_NAME)
      pData(CONST_COL_RENT_GROUP_CODE) = cls.GetValue(CONST_COL_RENT_GROUP_CODE)
      pData(CONST_COL_RENT_GROUP_NAME) = pData(CONST_COL_EQ_TYPE_CODE) & "-" & pData(CONST_COL_RENT_GROUP_CODE) & " " & cls.GetValue(CONST_COL_RENT_GROUP_NAME)
      pData(CONST_COL_LICENSE_NUM) = cls.GetValue(CONST_COL_LICENSE_NUM)
      pData(CONST_COL_EQ_CAP_CODE) = cls.GetValue(CONST_COL_EQ_CAP_CODE)
      pData(CONST_COL_EQ_CAP_NAME) = cls.GetValue(CONST_COL_EQ_CAP_NAME)
      
      pData(CONST_COL_ENGINE_CUR_NUM) = cls.GetValue(CONST_COL_ENGINE_CUR_NUM)
      pData(CONST_COL_CHASSIS_NUM) = cls.GetValue(CONST_COL_CHASSIS_NUM)
      pData(CONST_COL_EQ_COST) = cls.GetValue(CONST_COL_EQ_COST)
      
      mArray.Add pData
     
   Next i
   mGridEX.Rebind

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function LoadDOH() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pData() As String
   Dim sDohNo As String
   Dim sFormat As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   LoadDOH = False
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If mskDoh_id.Text = sFormat Then
      mLock.UnlockUI: If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   
   sDohNo = Trim$(Format_Machine(Trim$(mskDoh_id.Text), False))
   
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   'If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDohNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E2_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , "หมายเลขเครื่องจักรกล") Then
      mskDoh_id.Text = ClearMskEd(mskDoh_id)
      mNew_Org_id = ""
      GoTo BEFORE_EXIT
    End If

   'Output Data
   
   pData(CONST_COL_SEQ) = mArray.ItemCount + 1
   mDOH_NO = gSaSc.SASDGetValue(rcode, "DOH_NO")
   mEQ_TYPE_CODE = gSaSc.SASDGetValue(rcode, "EQ_TYPE_CODE")
   mRENT_GROUP_CODE = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE")
   mRENT_GROUP_NAME = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   mEQ_MAKE_NAME = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")
   mEQ_CAP_NAME = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   mLICENSE_NUM = gSaSc.SASDGetValue(rcode, "LICENSE_NUM")
   mDoh_ID = gSaSc.SASDGetValue(rcode, "DOH_ID")
   mDohId_ForChk = mDoh_ID
   mCHASSIS_NUM = gSaSc.SASDGetValue(rcode, "CHASSIS_NUM")
   mENGINE_CUR_NUM = gSaSc.SASDGetValue(rcode, "ENGINE_CUR_NUM")

   
   txtRentGroupName.Text = mEQ_TYPE_CODE & "-" & mRENT_GROUP_CODE & " " & mRENT_GROUP_NAME
   mOWNER_ORG_ID = gSaSc.SASDGetValue(rcode, "OWNER_ORG_ID")
   mOrgId_ForChk = mOWNER_ORG_ID
   If mArray.ItemCount <= 0 Then
      mOld_Org_id = mOWNER_ORG_ID
      txtOld_org_id.Text = Format_Org(gSaSc.SASDGetValue(rcode, "OWNER_ORG_CODE"))
      txtOld_org_name.Text = gSaSc.SASDGetValue(rcode, "OWNER_ORG_NAME")
   End If

   LoadDOH = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDOH")
   Err.Raise gErrhandler.LastErrNo, "LoadDOH", gErrhandler.LastErrMsg
End Function



Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ChkApprove() As Boolean
On Error GoTo ErrHandle
   ChkApprove = False
   
   
   lblStatus.Caption = "'"
   lblStatus.Visible = False
   cmdApprove.enabled = False
   cmdDate(CONS_DOC_DATE).enabled = False
   cmdDate(CONS_APPR_DATE).enabled = False
   mskDate(CONS_DOC_DATE).enabled = False
   mskDate(CONS_APPR_DATE).enabled = False
   'txtApprNo.Locked = True
   Dim ctrl As control
   

            
            
            
            
     Select Case mTran_Status
      Case TRANS_STATUS_APPROVE
               lblStatus = "อนุมัติ"
               Call EnableFrameReciever(False)
               Call EnableFrameSender(True)
               cmdDelDetail.enabled = False
               cmdAddDetail.enabled = False
               cmdEditDetail.enabled = iMode = edit
               cmdApprove.enabled = (iMode = Ready) And cBoolTag(cmdApprove.tag) And (gUser.org_center = "Y")
               cmdApprove.Caption = "ยกเลิกอนุมัติ"
               cmdApproveSender.Caption = "อนุมัติส่งเครื่องจักรกล"
               cmdApproveSender.enabled = cBoolTag(cmdApproveSender.tag) And iMode = edit
               txtDoc_NO.enabled = iMode = edit
               txtDoc_NO.Locked = Not (iMode = edit)
               cmdDate(CONS_DOC_DATE).enabled = iMode = edit
               mskDate(CONS_DOC_DATE).enabled = iMode = edit
      Case TRANS_STATUS_CHECK:
               lblStatus = "ตรวจรับเครื่องจักรกล"
               Call EnableFrameSender(False)
               Call EnableFrameReciever(False)
               cmdEdit.enabled = False
               cmdApprove.Visible = False
      Case TRANS_STATUS_OPEN:
               lblStatus = "จัดทำข้อมูล"
               cmdApprove.Caption = "อนุมัติ"
               Call EnableFrameSender(False)
               Call EnableFrameReciever(False)
               cmdApprove.enabled = True And (iMode = Ready) And cBoolTag(cmdApprove.tag) And (gUser.org_center = "Y")
               cmdApprove.Visible = True And (iMode = Ready) And cBoolTag(cmdApprove.tag)
               'cmdDate(CONS_DOC_DATE).enabled = iMode = edit
               cmdDate(CONS_APPR_DATE).enabled = iMode = edit
               'txtApprNo.Locked = Not iMode = edit
              ' mskDate(CONS_DOC_DATE).enabled = iMode = edit
               mskDate(CONS_APPR_DATE).enabled = iMode = edit
      Case TRANS_STATUS_SEND:
               lblStatus = "ส่งมอบเครื่องจักรกล"
               Call EnableFrameSender(False)
               Call EnableFrameReciever(True)
               cmdDelDetail.enabled = False
               cmdAddDetail.enabled = False
               cmdEditDetail.enabled = iMode = edit
               cmdApprove.Visible = False
               cmdApproveSender.Caption = "ยกเลิกอนุมัติส่งเครื่องจักรกล"
               cmdApproveSender.enabled = cBoolTag(cmdApproveSender.tag) And iMode = edit
      Case "": ' กดเพิ่มครั้งแรก
               cmdDate(CONS_DOC_DATE).enabled = iMode = Add
               cmdDate(CONS_APPR_DATE).enabled = iMode = Add
               'txtApprNo.Locked = Not iMode = Add
               mskDate(CONS_DOC_DATE).enabled = iMode = Add
               mskDate(CONS_APPR_DATE).enabled = iMode = Add
               Call EnableFrameSender(False)
               Call EnableFrameReciever(False)
               cmdApprove.Visible = False
               GoTo BEFORE_EXIT
      Case Else:  GoTo BEFORE_EXIT
   End Select
   
   lblStatus = "สถานะ : " & lblStatus
   lblStatus.Visible = True
   
   ChkApprove = True
BEFORE_EXIT:
   If mTran_Status <> TRANS_STATUS_CHECK And mNew_Org_id <> gUser.Org_ID Then
      Call EnableFrameReciever(False)
      cmdApproveRecieve.enabled = False
   End If
   If mTran_Status <> TRANS_STATUS_CHECK And mOld_Org_id <> gUser.Org_ID Then
      Call EnableFrameSender(False)
      cmdApproveSender.enabled = False
   End If
   If mDoc_org_id <> "" And mDoc_org_id <> gUser.Org_ID Then
      cmdAddDetail.enabled = False
      cmdDelDetail.enabled = False
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkApprove")
   Err.Raise gErrhandler.LastErrNo, "chkApprove", gErrhandler.LastErrMsg
End Function


Private Function EnableFrameSender(value As Boolean) As Boolean
On Error GoTo ErrHandle

   If value And iMode <> Add And iMode <> edit Then
      GoTo BEFORE_EXIT
   End If
   
   mskDate(CONS_AUDIT_DATE).enabled = value
   mskDate(CONS_SENDER_DATE).enabled = value
   mskDate(CONS_ACC_DATE).enabled = value
   mskDate(CONS_P126_APPR_DATE).enabled = value
   
   cmdDate(CONS_AUDIT_DATE).enabled = value
   cmdDate(CONS_SENDER_DATE).enabled = value
   cmdDate(CONS_ACC_DATE).enabled = value
   cmdDate(CONS_P126_APPR_DATE).enabled = value
   
   cboAuditName.Locked = Not value
   cboSenderName.Locked = Not value
   cboAccName.Locked = Not value
   cboApprName.Locked = Not value
   txtRemark.Locked = Not value
   txtAuditPos.Locked = Not value: txtAuditPos.enabled = value
   txtSenderPos.Locked = Not value: txtSenderPos.enabled = value
   txtAccPos.Locked = Not value: txtAccPos.enabled = value
   txtApprPos.Locked = Not value: txtApprPos.enabled = value
   cmdApproveSender.enabled = value And cBoolTag(cmdApproveSender.tag)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableFrameSender")
   Err.Raise gErrhandler.LastErrNo, "EnableFrameSender", gErrhandler.LastErrMsg
End Function

Private Function EnableFrameReciever(value As Boolean) As Boolean
On Error GoTo ErrHandle

      
   If value And iMode <> Add And iMode <> edit Then
      GoTo BEFORE_EXIT
   End If

   mskDate(CONS_HEAD_STORE_DATE).enabled = value
   mskDate(CONS_STORE_DATE).enabled = value
   
   cmdDate(CONS_HEAD_STORE_DATE).enabled = value
   cmdDate(CONS_STORE_DATE).enabled = value
   
   
   mskDate(CONS_HEAD_OFF_DATE).enabled = value
   cmdDate(CONS_HEAD_OFF_DATE).enabled = value
   
   cboHeadStoreName.Locked = Not value
   cboStoreName.Locked = Not value
   txtHeadStorePos.Locked = Not value
   txtStorePos.Locked = Not value
   'cmdApproveRecieve.enabled = Not value
   txtRemark_Receive.Locked = Not value
   
   cmdDate(CONS_HEAD_OFF_DATE).enabled = value
   cboHeadOffName.Locked = Not value
   txtHeadOffPos.Locked = Not value: txtHeadOffPos.enabled = value
   
   cmdApproveRecieve.enabled = value And cBoolTag(cmdApproveRecieve.tag)
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableFrameReciever")
   Err.Raise gErrhandler.LastErrNo, "EnableFrameReciever", gErrhandler.LastErrMsg
End Function

Private Function LoadDataOrg() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   sDataOrg = Format_Org(MskNew_Org_id.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", org_center) Then GoTo BEFORE_EXIT

   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetOrg", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label8(0).Caption) Then mNew_Org_id = "": GoTo BEFORE_EXIT

   'Output Data
   mNew_Org_id = ""
   mNew_Org_id = gSaSc.SASDGetValue(rcode, "ORG_ID")
   txtNew_org_name.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle


   ValidateData = False
   
   If Trim$(txtApprNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อ้างถึง เลขที่อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtApprNo.enabled Then txtApprNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CONS_APPR_DATE).Text, True, , Label2(1).Caption, True, False) Then
      mLock.UnlockUI
      If mskDate(CONS_APPR_DATE).enabled Then mskDate(CONS_APPR_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

'   If Trim$(txtDoc_NO.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, Label1(0).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'
'
   If Not Validate_Date(mskDate(CONS_DOC_DATE).Text, False, , Label2(0).Caption) Then
      mLock.UnlockUI
      If mskDate(CONS_DOC_DATE).enabled Then mskDate(CONS_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Not ValidateDateFromTo(mskDate(CONS_DOC_DATE).Text, mskDate(CONS_APPR_DATE).Text, Label2(0).Caption, Label2(1).Caption, False) Then
'      mLock.UnlockUI
'      If mskDate(CONS_APPR_DATE).enabled Then mskDate(CONS_APPR_DATE).SetFocus
'      GoTo BEFORE_EXIT
'   End If
 
   If Not Validate_Org(MskNew_Org_id, True, Label8(0).Caption) Then
      mLock.UnlockUI
      If MskNew_Org_id.enabled Then MskNew_Org_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataOrg Then mLock.UnlockUI: If MskNew_Org_id.enabled Then MskNew_Org_id.SetFocus: GoTo BEFORE_EXIT
   
   
   If Trim$(mOld_Org_id) = Trim$(mNew_Org_id) Then
      Call GetResMsg(0, "ข้อมูลต้นสังกัดใหม่ไม่ถูกต้อง เนื่องจากมีค่าเท่ากับ เจ้าของต้นสังกัดเดิม", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskNew_Org_id.enabled Then MskNew_Org_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mArray.ItemCount < 1 Then
      'Call GetResMsg(0, "หมายเลขเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      MsgBox "กรุณาระบุข้อมูลรายละเอียดการโอนย้ายสังกัดของเครื่องจักรกล อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskDoh_id.enabled Then
         mskDoh_id.SetFocus
      ElseIf cmdDetailSave.enabled And cmdDetailSave.Visible Then
         cmdDetailSave.SetFocus
      ElseIf cmdAddDetail.enabled And cmdAddDetail.Visible Then
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   ' ข้อมูลใน grid not > 0 then goto BEFORE_EXIT
   
'   If Not ValidateApprove_SENDER(True) Then
'      GoTo BEFORE_EXIT
'   End If
   
   
'   If Not ValidateApprove_RECIEVE(True) Then
'      GoTo BEFORE_EXIT
'   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False
   
   If Not Validate_MskMachine(mskDoh_id, True, "หมายเลขเครื่องจักรกล") Then
      mLock.UnlockUI
      If mskDoh_id.enabled Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function
Private Function GetPData(pData() As String) As Boolean
On Error GoTo ErrHandle
GetPData = False

    ReDim pData(0 To CONST_COL_COUNT) As String
   'pData(CONST_COL_SEQ) = mArray.ItemCount + 1
  ' If Not LoadDOH Then GoTo BEFORE_EXIT
   
   
   pData(CONST_COL_SEQ) = mArray.ItemCount + 1
   pData(CONST_COL_DOH_NO) = mDOH_NO
   If Not LoadDOH Then GoTo BEFORE_EXIT
   pData(CONST_COL_RENT_GROUP_NAME) = mEQ_TYPE_CODE & "-" & mRENT_GROUP_CODE & " " & mRENT_GROUP_NAME
   pData(CONST_COL_EQ_MAKE_NAME) = mEQ_MAKE_NAME
   pData(CONST_COL_EQ_CAP_NAME) = mEQ_CAP_NAME
   pData(CONST_COL_LICENSE_NUM) = mLICENSE_NUM
   pData(CONST_COL_DOH_ID) = mDoh_ID
   pData(CONST_COL_REMARK) = Trim(txtRemark.Text)
   pData(CONST_COL_REMARK_RECIEVE) = Trim(txtRemark_Receive.Text)


   pData(CONST_COL_OWNER_ORG_ID) = mOWNER_ORG_ID
   pData(CONST_COL_EQ_TYPE_CODE) = mRENT_GROUP_CODE
   pData(CONST_COL_EQ_MAKE_CODE) = mEQ_MAKE_CODE
   pData(CONST_COL_EQ_CAP_CODE) = mEQ_CAP_CODE
   pData(CONST_COL_TRANS_D_ID) = mTRANS_D_ID
   pData(CONST_COL_EQ_TYPE_NAME) = mEQ_TYPE_NAME
   pData(CONST_COL_RENT_GROUP_CODE) = mRENT_GROUP_CODE
   

 
GetPData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPData")
   Err.Raise gErrhandler.LastErrNo, "GetPData", gErrhandler.LastErrMsg
End Function
Private Function EditDetail() As Boolean
On Error GoTo ErrHandle
EditDetail = False
   Dim pData() As String
   Dim currRow As Long
   
   If Not GetPData(pData) Then GoTo BEFORE_EXIT
   currRow = grdData.row

   
   mArray(currRow, CONST_COL_DOH_NO) = pData(CONST_COL_DOH_NO)
   mArray(currRow, CONST_COL_RENT_GROUP_NAME) = pData(CONST_COL_RENT_GROUP_NAME)
   mArray(currRow, CONST_COL_EQ_MAKE_NAME) = pData(CONST_COL_EQ_MAKE_NAME)
   mArray(currRow, CONST_COL_EQ_CAP_NAME) = pData(CONST_COL_EQ_CAP_NAME)
   mArray(currRow, CONST_COL_LICENSE_NUM) = pData(CONST_COL_LICENSE_NUM)
   mArray(currRow, CONST_COL_DOH_ID) = pData(CONST_COL_DOH_ID)
   mArray(currRow, CONST_COL_REMARK) = pData(CONST_COL_REMARK)
   mArray(currRow, CONST_COL_REMARK_RECIEVE) = pData(CONST_COL_REMARK_RECIEVE)


   mArray(currRow, CONST_COL_EQ_TYPE_CODE) = pData(CONST_COL_EQ_TYPE_CODE)
   mArray(currRow, CONST_COL_EQ_MAKE_CODE) = pData(CONST_COL_EQ_MAKE_CODE)
   mArray(currRow, CONST_COL_EQ_CAP_CODE) = pData(CONST_COL_EQ_CAP_CODE)
   mArray(currRow, CONST_COL_TRANS_D_ID) = pData(CONST_COL_TRANS_D_ID)
   mArray(currRow, CONST_COL_EQ_TYPE_NAME) = pData(CONST_COL_EQ_TYPE_NAME)
   mArray(currRow, CONST_COL_RENT_GROUP_CODE) = pData(CONST_COL_RENT_GROUP_CODE)
   Call mGridEX.Rebind
   grdData.row = currRow
EditDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditDetail")
   Err.Raise gErrhandler.LastErrNo, "EditDetail", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

Dim sBUDGET_YEAR As String: Dim sDOC_NO As String
Dim sDOC_DATE As String: Dim sAPPR_DATE As String: Dim sREC_DATE As String
Dim sDOH_ID As String: Dim sFROM_ORG_ID As String
Dim sTO_ORG_ID As String: Dim sREMARK As String
Dim sTRANS_ID As String
Dim sAUDIT_POS As String: Dim sAUDIT_DATE As String: Dim sACC_NAME As String
Dim sACC_POS As String: Dim sACC_DATE As String: Dim sSENDER_NAME As String
Dim sSENDER_POS As String: Dim sSENDER_DATE As String: Dim sSTORE_NAME As String
Dim sSTORE_POS As String: Dim sSTORE_DATE As String: Dim sHEAD_STORE_NAME As String
Dim sHEAD_STORE_POS As String: Dim sHEAD_STORE_DATE As String: Dim sAPPR_NAME As String
Dim sAPPR_POS As String: Dim sHEAD_OFF_NAME As String
Dim sHEAD_OFF_POS As String: Dim sHEAD_OFF_DATE As String: Dim sAUDIT_NAME As String
Dim sREMARK_REC As String: Dim sTRANS_D_ID As String: Dim sDoh_No As String
Dim i As Long

AddVar = True


   
   sTRANS_ID = Trim$(trans_id)
   sDOC_NO = Trim$(txtDoc_NO.Text)
   sDOC_DATE = Trim$(DateDMY2YMD(Trim$(mskDate(CONS_DOC_DATE).Text)))
   sAPPR_DATE = Trim$(DateDMY2YMD(Trim$(mskDate(CONS_APPR_DATE).Text)))
   'sREC_DATE = DateDMY2YMD(Trim$(mskDate(CONS_REC_DATE).Text))
   
   sFROM_ORG_ID = Trim$(mOld_Org_id)
   sTO_ORG_ID = Trim$(mNew_Org_id)
   
   
   sBUDGET_YEAR = Trim$(GetBudgetYear(Trim$(mskDate(CONS_APPR_DATE).Text))) 'budget_year เอามาจา trans_date
    
   sAUDIT_NAME = cboAuditName.Text
   sAUDIT_POS = txtAuditPos.Text
   sAUDIT_DATE = mskDate(CONS_AUDIT_DATE).Text
   sACC_NAME = cboAccName.Text
   sACC_POS = txtAccPos.Text
   sACC_DATE = mskDate(CONS_ACC_DATE).Text
   sSENDER_NAME = cboSenderName.Text
   sSENDER_POS = txtSenderPos.Text
   sSENDER_DATE = mskDate(CONS_SENDER_DATE).Text
   sSTORE_NAME = cboStoreName.Text
   sSTORE_POS = txtStorePos.Text
   sSTORE_DATE = mskDate(CONS_STORE_DATE).Text
   sHEAD_STORE_NAME = cboHeadStoreName.Text
   sHEAD_STORE_POS = txtHeadStorePos.Text
   sHEAD_STORE_DATE = mskDate(CONS_HEAD_STORE_DATE).Text
   sAPPR_NAME = cboApprName.Text
   sAPPR_POS = txtApprPos.Text
   sAPPR_DATE = mskDate(CONS_APPR_DATE).Text
   sHEAD_OFF_NAME = cboHeadOffName.Text
   sHEAD_OFF_POS = txtHeadOffPos.Text
   sHEAD_OFF_DATE = mskDate(CONS_HEAD_OFF_DATE).Text


   sAUDIT_DATE = DateDMY2YMD(sAUDIT_DATE)
   sACC_DATE = DateDMY2YMD(sACC_DATE)
   sSENDER_DATE = DateDMY2YMD(sSENDER_DATE)
   sSTORE_DATE = DateDMY2YMD(sSTORE_DATE)
   sHEAD_STORE_DATE = DateDMY2YMD(sHEAD_STORE_DATE)
   sAPPR_DATE = DateDMY2YMD(sAPPR_DATE)
   sHEAD_OFF_DATE = DateDMY2YMD(sHEAD_OFF_DATE)

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSaSc, pSASD, "CENTER_FLAG", gUser.org_center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_NO", Trim$(txtApprNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_DATE", sAPPR_DATE) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOGIN_ORG", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OLD_ORG_ID", mOld_Org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NEW_ORG_ID", sTO_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_AUDIT_NAME", sAUDIT_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_AUDIT_POS", sAUDIT_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_AUDIT_DATE", sAUDIT_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_ACC_NAME", sACC_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_ACC_POS", sACC_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_ACC_DATE", sACC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_SENDER_NAME", sSENDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_SENDER_POS", sSENDER_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_SENDER_DATE", sSENDER_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_STORE_NAME", sSTORE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_STORE_POS", sSTORE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_STORE_DATE", sSTORE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_HEAD_STORE_NAME", sHEAD_STORE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_HEAD_STORE_POS", sHEAD_STORE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_HEAD_STORE_DATE", sHEAD_STORE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_APPR_NAME", sAPPR_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_APPR_POS", sAPPR_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_APPR_DATE", DateDMY2YMD(mskDate(CONS_P126_APPR_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_HEAD_OFF_NAME", sHEAD_OFF_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_HEAD_OFF_POS", sHEAD_OFF_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_HEAD_OFF_DATE", sHEAD_OFF_DATE) Then GoTo BEFORE_EXIT

   For i = 0 To mArray.ItemCount - 1
   
      sDOH_ID = Trim$(mArray(i + 1, CONST_COL_DOH_ID))
      sREMARK = Trim$(mArray(i + 1, CONST_COL_REMARK))
      sREMARK_REC = Trim$(mArray(i + 1, CONST_COL_REMARK_RECIEVE))
      sTRANS_D_ID = Trim$(mArray(i + 1, CONST_COL_TRANS_D_ID))
      sDoh_No = Format_Machine(mArray(i + 1, CONST_COL_DOH_NO), False)
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_NO", sDoh_No, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", sDOH_ID, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", sREMARK, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CAUSE_REC", sREMARK_REC, i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TRANS_D_ID", sTRANS_D_ID, i) Then GoTo BEFORE_EXIT
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", i) Then GoTo BEFORE_EXIT

AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDOC_NO As String
Dim sDOC_DATE As String
Dim sAPPR_DATE As String
Dim sDoh_No As String
Dim sOld_org_id As String
Dim sNew_org_id As String
Dim sREMARK As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
InsertData = False

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_STATUS", TRANS_STATUS_OPEN) Then GoTo BEFORE_EXIT



   If Not CallService(gSaSc, "E1_InsTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   
   
   If pMsg <> "" Then
      mLock.UnlockUI
      If InStr(pMsg, "DOC_NO") > 0 Then
         If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
      End If
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   


InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDOC_NO As String
Dim sDOC_DATE As String
Dim sAPPR_DATE As String
Dim sDoh_No As String
'Dim sOld_Org_id As String
'Dim sNew_Org_id As String
Dim sREMARK As String

UpdateData = False

   sDOC_NO = Trim$(txtDoc_NO.Text)
   sDOC_DATE = DateDMY2YMD(mskDate(CONS_DOC_DATE).Text)
   sAPPR_DATE = DateDMY2YMD(mskDate(CONS_APPR_DATE).Text)
   sDoh_No = Format_Machine(Trim$(mskDoh_id.Text), False)
   sREMARK = Trim$(txtRemark.Text)
   
   pSASD = gSaSc.SASDAlloc
   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_ID", trans_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "0") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
DeleteData = False
   pSASD = gSaSc.SASDAlloc

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CENTER_FLAG", gUser.org_center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_DelTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Function Approve_DOC() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String




Dim sREMARK As String

Approve_DOC = False

   pSASD = gSaSc.SASDAlloc

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_DATE", DateDMY2YMD(mskDate(CONS_APPR_DATE).Text)) Then GoTo BEFORE_EXIT
   If mTran_Status = TRANS_STATUS_OPEN Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", SERVICE_OPTION_APPROVE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_STATUS", TRANS_STATUS_APPROVE) Then GoTo BEFORE_EXIT
   ElseIf mTran_Status = TRANS_STATUS_APPROVE Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", SERVICE_OPTION_CANCEL_APPROVE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_STATUS", TRANS_STATUS_OPEN) Then GoTo BEFORE_EXIT
   End If
 
   If Not CallService(gSaSc, "E1_UpdTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

Approve_DOC = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Approve_DOC")
   Err.Raise gErrhandler.LastErrNo, "Approve_DOC", gErrhandler.LastErrMsg
End Function

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRemark)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRemark_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function Approve_SENDER() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String


Approve_SENDER = False

  
   pSASD = gSaSc.SASDAlloc

   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT


   
   If mTran_Status = TRANS_STATUS_APPROVE Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_STATUS", TRANS_STATUS_SEND) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", SERVICE_OPTION_SEND) Then GoTo BEFORE_EXIT
   ElseIf mTran_Status = TRANS_STATUS_SEND Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_STATUS", TRANS_STATUS_APPROVE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", SERVICE_OPTION_CANCEL) Then GoTo BEFORE_EXIT
   End If
   If Not CallService(gSaSc, "E1_UpdTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

Approve_SENDER = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Approve_SENDER")
   Err.Raise gErrhandler.LastErrNo, "Approve_SENDER", gErrhandler.LastErrMsg
End Function


Private Function Approve_RECIEVE() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String


Approve_RECIEVE = False

   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", SERVICE_OPTION_RECIEVE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_STATUS", TRANS_STATUS_CHECK) Then GoTo BEFORE_EXIT

   
   If Not CallService(gSaSc, "E1_UpdTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   

   
   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

Approve_RECIEVE = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Approve_RECIEVE")
   Err.Raise gErrhandler.LastErrNo, "Approve_RECIEVE", gErrhandler.LastErrMsg
End Function


Private Sub SetTab()
On Error GoTo ErrHandle

   stbDetail.AddMenu ("รายละเอียดเครื่องจักรกล")
   stbDetail.AddMenu ("ลงชื่อผู้โอน")
   stbDetail.AddMenu ("ลงชื่อผู้รับโอน")
   stbDetail.Selected(0) = True
   stbDetail.ShowMenu
   
   
   fraSender.Top = 2280
   fraSender.left = 180
   fraSender.Height = 3945
   fraSender.Width = 11340
   
   
   fraRecieve.Top = fraSender.Top
   fraRecieve.left = fraSender.left
   fraRecieve.Height = fraSender.Height
   fraRecieve.Width = fraSender.Width
   
   
   fraMachine.Top = fraSender.Top
   fraMachine.left = fraSender.left
   fraMachine.Height = fraSender.Height
   fraMachine.Width = fraSender.Width
   
   stbDetail.left = fraSender.left
   
   Call EnableFrameReciever(False)
   Call EnableFrameSender(False)
               
               
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
End Sub
Private Function ValidateApprove_DOC() As Boolean
On Error GoTo ErrHandle
   ValidateApprove_DOC = False
   If mTran_Status <> TRANS_STATUS_OPEN And mTran_Status <> TRANS_STATUS_APPROVE Then GoTo BEFORE_EXIT
   
'   If Not ValidateDateFromTo(mskDate(CONS_DOC_DATE).Text, mskDate(CONS_APPR_DATE).Text, Label2(0).Caption, Label2(1).Caption, False) Then
'      mLock.UnlockUI
'      If mskDate(CONS_APPR_DATE).enabled Then mskDate(CONS_APPR_DATE).SetFocus
'      GoTo BEFORE_EXIT
'   End If

   
   ValidateApprove_DOC = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprove")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprove", gErrhandler.LastErrMsg
End Function

Private Function ValidateApprove_SENDER(Optional bRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   ValidateApprove_SENDER = False
   
   If mTran_Status <> TRANS_STATUS_APPROVE And mTran_Status <> TRANS_STATUS_SEND Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboAuditName.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้ตรวจทาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If cboAuditName.enabled Then cboAuditName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtAuditPos.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ตรวจทาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If txtAuditPos.enabled Then txtAuditPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONS_AUDIT_DATE).Text, bRequire, , "วันที่ ผู้ตรวจทาน") Then
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If mskDate(CONS_AUDIT_DATE).enabled Then mskDate(CONS_AUDIT_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(cboAccName.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้ลงบัญชีจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If cboAccName.enabled Then cboAccName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtAccPos.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ลงบัญชีจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If txtAccPos.enabled Then txtAccPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONS_ACC_DATE).Text, bRequire, , "วันที่ ผู้ลงบัญชีจ่าย") Then
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If mskDate(CONS_ACC_DATE).enabled Then mskDate(CONS_ACC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(cboSenderName.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้ส่งมอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If cboSenderName.enabled Then cboSenderName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtSenderPos.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ส่งมอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If txtSenderPos.enabled Then txtSenderPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONS_SENDER_DATE).Text, bRequire, , "วันที่ ผู้ส่งมอบ") Then
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If mskDate(CONS_SENDER_DATE).enabled Then mskDate(CONS_SENDER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(CONS_APPR_DATE).Text, mskDate(CONS_SENDER_DATE).Text, "วันที่อนุมัติ", "วันที่ ผู้ส่งมอบ", False, False) Then
      Call GetResMsg(0, "วันที่ (ส่งมอบ) ต้องไม่น้อยกว่าวันที่อนุมัติ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If mskDate(CONS_SENDER_DATE).enabled Then mskDate(CONS_SENDER_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboApprName.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If cboApprName.enabled Then cboApprName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtApprPos.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If txtApprPos.enabled Then txtApprPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONS_P126_APPR_DATE).Text, bRequire, , "วันที่ ผู้อนุมัติ") Then
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI
      If mskDate(CONS_P126_APPR_DATE).enabled Then mskDate(CONS_P126_APPR_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   
   If Not cls.AddCombo(cboAuditName) Then
      mLock.UnlockUI
      cboAuditName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboAccName) Then
      mLock.UnlockUI
      cboAccName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboSenderName) Then
      mLock.UnlockUI
      cboSenderName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboApprName) Then
      mLock.UnlockUI
      cboApprName.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   
   If Not cls.IsDupplicate(1) Then
      mLock.UnlockUI
      cboAuditName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.IsDupplicate(2) Then
      mLock.UnlockUI
      cboAccName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.IsDupplicate(3) Then
      mLock.UnlockUI
      cboSenderName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.IsDupplicate(4) Then
      mLock.UnlockUI
      cboApprName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then GoTo BEFORE_EXIT

   
   ValidateApprove_SENDER = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprove_SENDER")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprove_SENDER", gErrhandler.LastErrMsg
End Function

Private Function ValidateApprove_SENDER_File(data() As String, Optional bRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
   
   'Validate Same as ValidateApprove_SENDER Function
   
   ValidateApprove_SENDER_File = False
   
   If Trim$(data(COL_IMPORT_HEADER.AUDIT_NAME)) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้ตรวจทาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Trim$(data(COL_IMPORT_HEADER.AUDIT_POS)) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ตรวจทาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(data(COL_IMPORT_HEADER.AUDIT_DATE), bRequire, , "วันที่ ผู้ตรวจทาน") Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(data(COL_IMPORT_HEADER.ACC_NAME)) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้ลงบัญชีจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Trim$(data(COL_IMPORT_HEADER.ACC_POS)) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ลงบัญชีจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(data(COL_IMPORT_HEADER.ACC_DATE), bRequire, , "วันที่ ผู้ลงบัญชีจ่าย") Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(data(COL_IMPORT_HEADER.SENDER_NAME)) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ ผู้ส่งมอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Trim$(data(COL_IMPORT_HEADER.SENDER_POS)) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ส่งมอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(data(COL_IMPORT_HEADER.SENDER_DATE), bRequire, , "วันที่ ผู้ส่งมอบ") Then
      GoTo BEFORE_EXIT
   End If
   If Not ValidateDateFromTo(data(COL_IMPORT_HEADER.APPROVE_DOC_DATE), data(COL_IMPORT_HEADER.SENDER_DATE), "วันที่อนุมัติ", "วันที่ ผู้ส่งมอบ", False, False) Then
      Call GetResMsg(0, "วันที่ (ส่งมอบ) ต้องไม่น้อยกว่าวันที่อนุมัติ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If


   If Trim$(data(COL_IMPORT_HEADER.APPROVE_NAME)) = "" And bRequire Then
      GoTo BEFORE_EXIT
   End If
   If Trim$(data(COL_IMPORT_HEADER.APPROVE_POS)) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(data(COL_IMPORT_HEADER.APPROVE_DATE), bRequire, , "วันที่ ผู้อนุมัติ") Then
      GoTo BEFORE_EXIT
   End If
      
   ValidateApprove_SENDER_File = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprove_SENDER_File")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprove_SENDER_File", gErrhandler.LastErrMsg
End Function

Private Function ValidateApprove_RECIEVE(Optional bRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   
   ValidateApprove_RECIEVE = False
   

   If mTran_Status <> TRANS_STATUS_SEND And Not (mTran_Status = TRANS_STATUS_APPROVE And Not bRequire) Then GoTo BEFORE_EXIT
   
   
   If Trim$(cboStoreName.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ เจ้าหน้าที่พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If cboStoreName.enabled Then cboStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtStorePos.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง เจ้าหน้าที่พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If txtStorePos.enabled Then txtStorePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONS_STORE_DATE).Text, bRequire, , "วันที่ เจ้าหน้าที่พัสดุ") Then
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If mskDate(CONS_STORE_DATE).enabled Then mskDate(CONS_STORE_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ValidateDateFromTo(mskDate(CONS_APPR_DATE).Text, mskDate(CONS_STORE_DATE).Text, "วันที่อนุมัติ", "วันที่ หัวหน้าพัสดุ", False, False) Then
      Call GetResMsg(0, " วันที่ (เจ้าหน้าที่พัสดุ) ต้องไม่น้อยกว่าวันที่อนุมัติ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If mskDate(CONS_STORE_DATE).enabled Then mskDate(CONS_STORE_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(cboHeadStoreName.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ หัวหน้าพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If cboHeadStoreName.enabled Then cboHeadStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHeadStorePos.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง หัวหน้าพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If txtHeadStorePos.enabled Then txtHeadStorePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONS_HEAD_STORE_DATE).Text, bRequire, , "วันที่ หัวหน้าพัสดุ") Then
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If mskDate(CONS_HEAD_STORE_DATE).enabled Then mskDate(CONS_HEAD_STORE_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboHeadOffName.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ หัวหน้าหน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If cboHeadOffName.enabled Then cboHeadOffName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHeadOffPos.Text) = "" And bRequire Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง หัวหน้าหน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If txtHeadOffPos.enabled Then txtHeadOffPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CONS_HEAD_OFF_DATE).Text, bRequire, , "วันที่ หัวหน้าหน่วยงาน") Then
      Call stbDetail.Click_Tab(2)
      mLock.UnlockUI
      If mskDate(CONS_HEAD_OFF_DATE).enabled Then mskDate(CONS_HEAD_OFF_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not cls.AddCombo(cboStoreName) Then
      mLock.UnlockUI
      cboStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboHeadStoreName) Then
      mLock.UnlockUI
      cboHeadStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.AddCombo(cboHeadOffName) Then
      mLock.UnlockUI
      cboHeadOffName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.IsDupplicate(1) Then
      mLock.UnlockUI
      cboStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.IsDupplicate(2) Then
      mLock.UnlockUI
      cboHeadStoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not cls.IsDupplicate(3) Then
      mLock.UnlockUI
      cboHeadOffName.SetFocus
      GoTo BEFORE_EXIT
   End If
  
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   ValidateApprove_RECIEVE = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprove_RECIEVE")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprove_RECIEVE", gErrhandler.LastErrMsg
End Function
Private Function GetLastTransOrg() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim serviceOption As String

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If mOld_Org_id = gUser.Org_ID Then
      serviceOption = "O"
   ElseIf mNew_Org_id = gUser.Org_ID Then
      serviceOption = "N"
   End If
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_ID", trans_id) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetLastTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False, Label8(0).Caption) Then GoTo BEFORE_EXIT
   




   If mOld_Org_id = gUser.Org_ID Then
      cboAuditName.Text = gSaSc.SASDGetValue(rcode, "P126_AUDIT_NAME")
      txtAuditPos.Text = gSaSc.SASDGetValue(rcode, "P126_AUDIT_POS")
      cboAccName.Text = gSaSc.SASDGetValue(rcode, "P126_ACC_NAME")
      txtAccPos.Text = gSaSc.SASDGetValue(rcode, "P126_ACC_POS")
      cboSenderName.Text = gSaSc.SASDGetValue(rcode, "P126_SENDER_NAME")
      txtSenderPos.Text = gSaSc.SASDGetValue(rcode, "P126_SENDER_POS")
      cboApprName.Text = gSaSc.SASDGetValue(rcode, "P126_APPR_NAME")
      txtApprPos.Text = gSaSc.SASDGetValue(rcode, "P126_APPR_POS")

   ElseIf mNew_Org_id = gUser.Org_ID Then
      cboStoreName.Text = gSaSc.SASDGetValue(rcode, "P126_STORE_NAME")
      txtStorePos.Text = gSaSc.SASDGetValue(rcode, "P126_STORE_POS")
      cboHeadStoreName.Text = gSaSc.SASDGetValue(rcode, "P126_HEAD_STORE_NAME")
      txtHeadStorePos.Text = gSaSc.SASDGetValue(rcode, "P126_HEAD_STORE_POS")
      cboHeadOffName.Text = gSaSc.SASDGetValue(rcode, "P126_HEAD_OFF_NAME")
      txtHeadOffPos.Text = gSaSc.SASDGetValue(rcode, "P126_HEAD_OFF_POS")
   End If
   
   GetLastTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLastTransOrg")
   Err.Raise gErrhandler.LastErrNo, "GetLastTransOrg", gErrhandler.LastErrMsg
End Function


Private Function ImportFile(path As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim arrData As Collection
Dim collHeader  As Collection
Dim collDetail  As Collection

Dim pData() As String
Dim tmpData As String
Dim i As Long
Dim j As Long
Dim tmp As String
Dim sMonth As String
Dim sYear As String
Dim cls As clsImportFile
Set cls = New clsImportFile
Dim FileData As TextStream
Dim countHeader As Long
Dim countDetail As Long

ImportFile = False

   If Not cls.OpenFile(path, FileData, COL_IMPORT_HEADER.count) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT

   Set arrData = cls.data
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   countHeader = 0
   countDetail = 0
   
   For i = 1 To arrData.count
   
      ReDim pData(COL_IMPORT_HEADER.count) As String
      pData = arrData(i)
      
      If pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = "" Then
         GoTo NEXT_LOOP
      ElseIf pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_DOCUMENT_DETAIL Then
         
         If Not ValidateHeader(pData, i) Then GoTo BEFORE_EXIT
         
         
         
         mFileBudgetEquipType = pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE)
         tmp = pData(COL_IMPORT_HEADER.FILE_DOC_NO)
         If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DOC_NO", pData(COL_IMPORT_HEADER.FILE_DOC_NO), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "APPR_NO", pData(COL_IMPORT_HEADER.FILE_APPR_NO), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DOC_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.FILE_DOC_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "APPR_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.APPROVE_DOC_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_ORG_CODE", pData(COL_IMPORT_HEADER.old_org_code), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "NEW_ORG_CODE", pData(COL_IMPORT_HEADER.new_org_code), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_AUDIT_NAME", pData(COL_IMPORT_HEADER.AUDIT_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_AUDIT_POS", pData(COL_IMPORT_HEADER.AUDIT_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_AUDIT_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.AUDIT_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_ACC_NAME", pData(COL_IMPORT_HEADER.ACC_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_ACC_POS", pData(COL_IMPORT_HEADER.ACC_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_ACC_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.ACC_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_SENDER_NAME", pData(COL_IMPORT_HEADER.SENDER_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_SENDER_POS", pData(COL_IMPORT_HEADER.SENDER_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_SENDER_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.SENDER_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_APPR_NAME", pData(COL_IMPORT_HEADER.APPROVE_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_APPR_POS", pData(COL_IMPORT_HEADER.APPROVE_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_APPR_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.APPROVE_DATE)), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_HEAD_OFF_NAME", pData(COL_IMPORT_HEADER.HEAD_OFF_NAME), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_HEAD_OFF_POS", pData(COL_IMPORT_HEADER.HEAD_OFF_POS), countHeader) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "P126_HEAD_OFF_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEAD_OFF_DATE)), countHeader) Then GoTo BEFORE_EXIT
         
         If countHeader > 0 Then
            If Not SASDAddVar_Array(gSaSc, pSASD, "RECORD_COUNT_P", countDetail, countHeader - 1) Then GoTo BEFORE_EXIT
         End If
         
         countHeader = countHeader + 1
         countDetail = 0
         GoTo NEXT_LOOP
      ElseIf pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_DATA_DETAIL Then
        
         If Not ValidateFileDetail(pData, i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_NO[" & countHeader - 1 & "]", Format_Machine(pData(COL_IMPORT_DETAIL.FILE_DOH_NO), False), countDetail) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK[" & countHeader - 1 & "]", pData(COL_IMPORT_DETAIL.FILE_REMARK), countDetail) Then GoTo BEFORE_EXIT
         countDetail = countDetail + 1
         GoTo NEXT_LOOP
      End If

NEXT_LOOP:
   Next i

   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", countHeader) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "RECORD_COUNT_P", countDetail, countHeader - 1) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_ImpTransOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   trans_id = gSaSc.SASDGetValue(rcode, "TRANS_ID")
   
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Call ClearAllData
   txtDoc_NO.Text = tmp
   iMode = Ready
   
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If Not LoadData() Then GoTo BEFORE_EXIT
   
ImportFile = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function
Private Function ValidateHeader(data() As String, row As Long) As Boolean
On Error GoTo ErrHandle
ValidateHeader = False
  
   Dim strMsg As String
   strMsg = " บรรทัดที่ " & row + 1 & " "
   
   If data(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเงินเครื่องจักรกล " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If data(COL_IMPORT_HEADER.FILE_DOC_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่หนังสืออนุมัติ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If data(COL_IMPORT_HEADER.FILE_APPR_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อ้างถึง เลขที่อนุมัติ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   
   If data(COL_IMPORT_HEADER.FILE_DOC_DATE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ลงวันที่ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(data(COL_IMPORT_HEADER.FILE_DOC_DATE), True, , "ลงวันที่ " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If
   
      
   If Len(data(COL_IMPORT_HEADER.FILE_APPR_NO)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "อ้างถึง เลขที่อนุมัติ " & strMsg, " ความยาวไม่เกิน 20 ตัวอีกษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If data(COL_IMPORT_HEADER.APPROVE_DOC_DATE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่อนุมัติ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(data(COL_IMPORT_HEADER.APPROVE_DOC_DATE), True, , "วันที่อนุมัติ " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Org_FullCode(data(COL_IMPORT_HEADER.old_org_code), "รหัสศูนย์เครื่องจักรกลเดิม " & strMsg) Then GoTo BEFORE_EXIT
   
   If Not Validate_Org_FullCode(data(COL_IMPORT_HEADER.new_org_code), "รหัสศูนย์เครื่องจักรกลใหม่ " & strMsg) Then GoTo BEFORE_EXIT
   
   If Format_Org(gUser.ORG_FULLCODE) <> data(COL_IMPORT_HEADER.old_org_code) Then
      ValidateHeader = True
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Name_Pos_Date(data, "ผู้ตรวจทาน " & strMsg, COL_IMPORT_HEADER.AUDIT_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "ผู้ลงบัญชีจ่าย  " & strMsg, COL_IMPORT_HEADER.ACC_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "ผู้ส่งมอบ " & strMsg, COL_IMPORT_HEADER.SENDER_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "ผู้อนุมัติ " & strMsg, COL_IMPORT_HEADER.APPROVE_NAME) Then GoTo BEFORE_EXIT
   If Not Validate_Name_Pos_Date(data, "หัวหน้าหน่วยงาน " & strMsg, COL_IMPORT_HEADER.HEAD_OFF_NAME) Then GoTo BEFORE_EXIT
   
   If Not ValidateApprove_SENDER_File(data, True) Then
      GoTo BEFORE_EXIT
   End If
   
ValidateHeader = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHeader")
   Err.Raise gErrhandler.LastErrNo, "ValidateHeader", gErrhandler.LastErrMsg
End Function
Private Function Validate_Name_Pos_Date(data() As String, strMsg As String, Index As Long) As Boolean
On Error GoTo ErrHandle
Validate_Name_Pos_Date = False

   
   If data(Index) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If data(Index + 1) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(data(Index + 2), True, , "ลงวันที่ " & strMsg, , False) Then
      GoTo BEFORE_EXIT
   End If
   
Validate_Name_Pos_Date = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Name_Pos_Date")
   Err.Raise gErrhandler.LastErrNo, "Validate_Name_Pos_Date", gErrhandler.LastErrMsg
End Function
Private Function ValidateFileDetail(data() As String, row As Long) As Boolean
On Error GoTo ErrHandle
   
   Dim strMsg As String
   strMsg = " บรรทัดที่ " & row + 1 & " "
   
   If Not Validate_Machine(data(COL_IMPORT_DETAIL.FILE_DOH_NO), , "หมายเลขเครื่องจักรกล" & strMsg) Then GoTo BEFORE_EXIT
   '  หมายเหตุผู้โอน
   ValidateFileDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileDetail", gErrhandler.LastErrMsg
End Function
Private Function SelectFileImport() As String
On Error GoTo ErrHandle

   exportToPdf.FileName = ""
   exportToPdf.DialogTitle = "ระบุชื่อ File"
   exportToPdf.InitDir = gAppPathReport
   exportToPdf.DefaultExt = "csv"
   exportToPdf.Flags = cdlOFNOverwritePrompt
   exportToPdf.Filter = "CSV (*.csv)|*.csv"
   exportToPdf.FilterIndex = 1
   exportToPdf.ShowOpen
   
   SelectFileImport = exportToPdf.FileName
      

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFileImpot")
   Err.Raise gErrhandler.LastErrNo, "SelectFileImpot", gErrhandler.LastErrMsg
End Function
