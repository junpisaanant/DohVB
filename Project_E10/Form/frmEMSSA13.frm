VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA13 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7545
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7545
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5335
      TabIndex        =   29
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4005
      TabIndex        =   28
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9085
      TabIndex        =   31
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2675
      TabIndex        =   27
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1345
      TabIndex        =   26
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   15
      TabIndex        =   25
      Top             =   6660
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   15
      TabIndex        =   34
      Top             =   0
      Width           =   11700
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1590
         Index           =   0
         Left            =   120
         TabIndex        =   39
         Top             =   1350
         Width           =   11460
         Begin VB.ComboBox cboModule 
            Height          =   315
            ItemData        =   "frmEMSSA13.frx":0000
            Left            =   8655
            List            =   "frmEMSSA13.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   154
            Top             =   1160
            Width           =   2700
         End
         Begin VB.CheckBox chkReqBgStep 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ขอสอบราคาก่อนกันเงินงบประมาณ"
            Height          =   255
            Left            =   840
            TabIndex        =   153
            Top             =   865
            Width           =   2715
         End
         Begin VB.ComboBox cboProcureMethod 
            Height          =   315
            ItemData        =   "frmEMSSA13.frx":0004
            Left            =   4695
            List            =   "frmEMSSA13.frx":0006
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   220
            Width           =   3315
         End
         Begin VB.ComboBox cboExpectDateType 
            Height          =   315
            ItemData        =   "frmEMSSA13.frx":0008
            Left            =   10170
            List            =   "frmEMSSA13.frx":000A
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   560
            Width           =   1185
         End
         Begin VB.Frame fraReqType 
            BackColor       =   &H00E8EFE0&
            Caption         =   "จัดซื้อ/จัดจ้าง "
            ForeColor       =   &H00FF0000&
            Height          =   680
            Left            =   120
            TabIndex        =   54
            Top             =   150
            Width           =   3810
            Begin VB.ComboBox cboReqType 
               Height          =   315
               Left            =   1215
               Style           =   2  'Dropdown List
               TabIndex        =   8
               Top             =   220
               Width           =   2475
            End
            Begin VB.Label lblReqType 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทการขอ"
               Height          =   195
               Left            =   150
               TabIndex        =   62
               Top             =   280
               Width           =   1005
            End
         End
         Begin EMS.SmartTextBox txtExpectDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   12
            Top             =   560
            Width           =   510
            _ExtentX        =   900
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtExpectPrice 
            Height          =   315
            Left            =   9600
            TabIndex        =   11
            Top             =   220
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtProcureReason 
            Height          =   315
            Left            =   840
            TabIndex        =   10
            Top             =   1155
            Width           =   6345
            _ExtentX        =   11192
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   80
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
         Begin EMS.SmartTextBox txtProcureRefNo 
            Height          =   315
            Left            =   4695
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   555
            Width           =   3315
            _ExtentX        =   5847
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เกณฑ์การพิจารณา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7300
            TabIndex        =   155
            Top             =   1215
            Width           =   1290
         End
         Begin VB.Label lblBaht 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   11040
            TabIndex        =   51
            Top             =   280
            Width           =   285
         End
         Begin VB.Label lblProcureRefNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึง"
            Height          =   195
            Left            =   4200
            TabIndex        =   61
            Top             =   620
            Width           =   420
         End
         Begin VB.Label lblProcureMethod 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "โดยวิธี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4155
            TabIndex        =   59
            Top             =   280
            Width           =   465
         End
         Begin VB.Label lblProcureReason 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เนื่องจาก"
            Height          =   195
            Left            =   150
            TabIndex        =   53
            Top             =   1220
            Width           =   630
         End
         Begin VB.Label lblExpectPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วงเงินที่จะซื้อ/จ้าง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8325
            TabIndex        =   52
            Top             =   280
            Width           =   1215
         End
         Begin VB.Label lblExpectDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ให้แล้วเสร็จภายใน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8205
            TabIndex        =   50
            Top             =   620
            Width           =   1335
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1590
         Index           =   2
         Left            =   120
         TabIndex        =   78
         Top             =   1350
         Width           =   11460
         Begin VB.CommandButton cmdRemark 
            Caption         =   "..."
            Height          =   300
            Index           =   4
            Left            =   10830
            TabIndex        =   160
            TabStop         =   0   'False
            Top             =   675
            Width           =   365
         End
         Begin VB.CommandButton cmdRemark 
            Caption         =   "..."
            Height          =   300
            Index           =   3
            Left            =   10830
            TabIndex        =   159
            TabStop         =   0   'False
            Top             =   307
            Width           =   365
         End
         Begin VB.CommandButton cmdRemark 
            Caption         =   "..."
            Height          =   300
            Index           =   2
            Left            =   5170
            TabIndex        =   158
            TabStop         =   0   'False
            Top             =   1057
            Width           =   365
         End
         Begin VB.CommandButton cmdRemark 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   5170
            TabIndex        =   157
            TabStop         =   0   'False
            Top             =   682
            Width           =   365
         End
         Begin VB.CommandButton cmdRemark 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   5170
            TabIndex        =   156
            TabStop         =   0   'False
            Top             =   307
            Width           =   365
         End
         Begin EMS.SmartTextBox txtRemark1 
            Height          =   315
            Left            =   510
            TabIndex        =   79
            Top             =   300
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   120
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
         Begin EMS.SmartTextBox txtRemark2 
            Height          =   315
            Left            =   510
            TabIndex        =   81
            Top             =   675
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   120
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
         Begin EMS.SmartTextBox txtRemark3 
            Height          =   315
            Left            =   510
            TabIndex        =   83
            Top             =   1050
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   120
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
         Begin EMS.SmartTextBox txtRemark4 
            Height          =   315
            Left            =   6165
            TabIndex        =   85
            Top             =   300
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   120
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
         Begin EMS.SmartTextBox txtRemark5 
            Height          =   690
            Left            =   6165
            TabIndex        =   86
            Top             =   675
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
            MultiLine       =   -1  'True
            ScrollBars      =   2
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
         Begin VB.Label lblRemark4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5925
            TabIndex        =   88
            Top             =   360
            Width           =   90
         End
         Begin VB.Label lblRemark5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "5"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5925
            TabIndex        =   87
            Top             =   675
            Width           =   90
         End
         Begin VB.Label lblRemark3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   84
            Top             =   1110
            Width           =   90
         End
         Begin VB.Label lblRemark2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   82
            Top             =   735
            Width           =   90
         End
         Begin VB.Label lblRemark1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   285
            TabIndex        =   80
            Top             =   360
            Width           =   75
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1590
         Index           =   1
         Left            =   120
         TabIndex        =   89
         Top             =   1350
         Width           =   11460
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9340
            Style           =   1  'Graphical
            TabIndex        =   131
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   9340
            Style           =   1  'Graphical
            TabIndex        =   110
            TabStop         =   0   'False
            Top             =   1155
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   9340
            Style           =   1  'Graphical
            TabIndex        =   107
            TabStop         =   0   'False
            Top             =   840
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   9340
            Style           =   1  'Graphical
            TabIndex        =   104
            TabStop         =   0   'False
            Top             =   525
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   8310
            TabIndex        =   105
            Top             =   525
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   8310
            TabIndex        =   108
            Top             =   840
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   4
            Left            =   8310
            TabIndex        =   111
            Top             =   1155
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprovePos 
            Height          =   315
            Left            =   4470
            TabIndex        =   94
            Top             =   1155
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtAuditPos 
            Height          =   315
            Left            =   4470
            TabIndex        =   93
            Top             =   840
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtControlBudgetPos 
            Height          =   315
            Left            =   4470
            TabIndex        =   92
            Top             =   525
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   50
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
         Begin EMS.SmartTextBox txtProposePos 
            Height          =   315
            Left            =   4470
            TabIndex        =   132
            Top             =   210
            Width           =   3135
            _ExtentX        =   5530
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   50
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
            Height          =   315
            Index           =   1
            Left            =   8310
            TabIndex        =   133
            Top             =   210
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboProposeName 
            Height          =   315
            Left            =   390
            TabIndex        =   144
            Top             =   210
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.ComboSelect cboControlBudgetName 
            Height          =   315
            Left            =   390
            TabIndex        =   145
            Top             =   525
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.ComboSelect cboAuditName 
            Height          =   315
            Left            =   390
            TabIndex        =   146
            Top             =   840
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.ComboSelect cboApproveName 
            Height          =   315
            Left            =   390
            TabIndex        =   147
            Top             =   1155
            Width           =   3300
            _ExtentX        =   5821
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
         Begin VB.Label lblProposeSeq 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   137
            Top             =   210
            Width           =   75
         End
         Begin VB.Label lblProposeName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขออนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9990
            TabIndex        =   136
            Top             =   210
            Width           =   705
         End
         Begin VB.Label lblProposePos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3840
            TabIndex        =   135
            Top             =   210
            Width           =   600
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   7950
            TabIndex        =   134
            Top             =   210
            Width           =   315
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   7950
            TabIndex        =   112
            Top             =   1155
            Width           =   315
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   7950
            TabIndex        =   109
            Top             =   840
            Width           =   315
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   7950
            TabIndex        =   106
            Top             =   525
            Width           =   315
         End
         Begin VB.Label lblApproveSeq 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "4"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   103
            Top             =   1155
            Width           =   90
         End
         Begin VB.Label lblControlBudgetSeq 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   102
            Top             =   525
            Width           =   90
         End
         Begin VB.Label lblAuditSeq 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   90
            TabIndex        =   101
            Top             =   840
            Width           =   90
         End
         Begin VB.Label lblControlBudgetPos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3840
            TabIndex        =   100
            Top             =   525
            Width           =   600
         End
         Begin VB.Label lblAuditPos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   3840
            TabIndex        =   99
            Top             =   840
            Width           =   600
         End
         Begin VB.Label lblApprovePos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   3840
            TabIndex        =   98
            Top             =   1155
            Width           =   600
         End
         Begin VB.Label lblControlBudgetName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ควบคุมงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9990
            TabIndex        =   97
            Top             =   525
            Width           =   1380
         End
         Begin VB.Label lblAuditName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจสอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9990
            TabIndex        =   96
            Top             =   840
            Width           =   765
         End
         Begin VB.Label lblApproveName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9990
            TabIndex        =   95
            Top             =   1155
            Width           =   525
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1590
         Index           =   4
         Left            =   120
         TabIndex        =   63
         Top             =   1350
         Width           =   11460
         Begin EMS.SmartTextBox txtCommittee3G1Pos 
            Height          =   315
            Left            =   4680
            TabIndex        =   22
            Top             =   1050
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCommittee2G1Pos 
            Height          =   315
            Left            =   4680
            TabIndex        =   21
            Top             =   675
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCommittee1G1Pos 
            Height          =   315
            Left            =   4680
            TabIndex        =   20
            Top             =   300
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.ComboSelect cboCommittee1G1Name 
            Height          =   315
            Left            =   390
            TabIndex        =   141
            Top             =   300
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.ComboSelect cboCommittee2G1Name 
            Height          =   315
            Left            =   390
            TabIndex        =   142
            Top             =   675
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.ComboSelect cboCommittee3G1Name 
            Height          =   315
            Left            =   390
            TabIndex        =   143
            Top             =   1050
            Width           =   3300
            _ExtentX        =   5821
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
         Begin VB.Label lblCommittee1G1Seq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   72
            Top             =   300
            Width           =   75
         End
         Begin VB.Label lblCommittee2G1Seq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   135
            TabIndex        =   71
            Top             =   675
            Width           =   90
         End
         Begin VB.Label lblCommittee3G1Seq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   135
            TabIndex        =   70
            Top             =   1050
            Width           =   90
         End
         Begin VB.Label lblCommittee1G1Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4020
            TabIndex        =   69
            Top             =   300
            Width           =   600
         End
         Begin VB.Label lblCommittee2G1Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   4020
            TabIndex        =   68
            Top             =   675
            Width           =   600
         End
         Begin VB.Label lblCommittee3G1Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   4020
            TabIndex        =   67
            Top             =   1050
            Width           =   600
         End
         Begin VB.Label lblCommittee1G1Name 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ ประธานกรรมการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8040
            TabIndex        =   66
            Top             =   300
            Width           =   2340
         End
         Begin VB.Label lblCommittee2G1Name 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ กรรมการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8040
            TabIndex        =   65
            Top             =   675
            Width           =   1785
         End
         Begin VB.Label lblCommittee3G1Name 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ กรรมการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8040
            TabIndex        =   64
            Top             =   1050
            Width           =   1785
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   1590
         Index           =   3
         Left            =   120
         TabIndex        =   40
         Top             =   1350
         Width           =   11460
         Begin VB.ComboBox cboCommittee1Res 
            Height          =   315
            ItemData        =   "frmEMSSA13.frx":000C
            Left            =   9180
            List            =   "frmEMSSA13.frx":000E
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   300
            Width           =   2150
         End
         Begin VB.ComboBox cboCommittee2Res 
            Height          =   315
            ItemData        =   "frmEMSSA13.frx":0010
            Left            =   9180
            List            =   "frmEMSSA13.frx":0012
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   675
            Width           =   2150
         End
         Begin VB.ComboBox cboCommittee3Res 
            Height          =   315
            ItemData        =   "frmEMSSA13.frx":0014
            Left            =   9180
            List            =   "frmEMSSA13.frx":0016
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   1050
            Width           =   2150
         End
         Begin EMS.SmartTextBox txtCommittee3Pos 
            Height          =   315
            Left            =   4680
            TabIndex        =   18
            Top             =   1050
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCommittee2Pos 
            Height          =   315
            Left            =   4680
            TabIndex        =   16
            Top             =   675
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCommittee1Pos 
            Height          =   315
            Left            =   4680
            TabIndex        =   14
            Top             =   300
            Width           =   3015
            _ExtentX        =   5318
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.ComboSelect cboCommittee1Name 
            Height          =   315
            Left            =   390
            TabIndex        =   138
            Top             =   300
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.ComboSelect cboCommittee2Name 
            Height          =   315
            Left            =   390
            TabIndex        =   139
            Top             =   675
            Width           =   3300
            _ExtentX        =   5821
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
         Begin EMS.ComboSelect cboCommittee3Name 
            Height          =   315
            Left            =   390
            TabIndex        =   140
            Top             =   1050
            Width           =   3300
            _ExtentX        =   5821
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
         Begin VB.Label lblCommittee1Seq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   49
            Top             =   300
            Width           =   75
         End
         Begin VB.Label lblCommittee2Seq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2"
            Height          =   195
            Left            =   135
            TabIndex        =   48
            Top             =   675
            Width           =   90
         End
         Begin VB.Label lblCommittee3Seq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "3"
            Height          =   195
            Left            =   135
            TabIndex        =   47
            Top             =   1050
            Width           =   90
         End
         Begin VB.Label lblCommittee1Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4020
            TabIndex        =   46
            Top             =   300
            Width           =   600
         End
         Begin VB.Label lblCommittee2Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   4020
            TabIndex        =   45
            Top             =   675
            Width           =   600
         End
         Begin VB.Label lblCommittee3Pos 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            Height          =   195
            Left            =   4020
            TabIndex        =   44
            Top             =   1050
            Width           =   600
         End
         Begin VB.Label lblCommittee1Res 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8040
            TabIndex        =   43
            Top             =   300
            Width           =   1080
         End
         Begin VB.Label lblCommittee2Res 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8040
            TabIndex        =   42
            Top             =   675
            Width           =   1080
         End
         Begin VB.Label lblCommittee3Res 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ความรับผิดชอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8040
            TabIndex        =   41
            Top             =   1050
            Width           =   1080
         End
      End
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   120
         TabIndex        =   122
         Top             =   6150
         Width           =   11400
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   510
            TabIndex        =   123
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3360
            TabIndex        =   124
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   6330
            TabIndex        =   125
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   9480
            TabIndex        =   126
            TabStop         =   0   'False
            Top             =   60
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   5610
            TabIndex        =   130
            Top             =   60
            Width           =   675
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8490
            TabIndex        =   129
            Top             =   60
            Width           =   885
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2670
            TabIndex        =   128
            Top             =   60
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   30
            TabIndex        =   127
            Top             =   60
            Width           =   435
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   5805
         Style           =   1  'Graphical
         TabIndex        =   90
         TabStop         =   0   'False
         Top             =   225
         Width           =   375
      End
      Begin VB.ComboBox cboVatType 
         Height          =   315
         Left            =   3420
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   580
         Width           =   2760
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   975
         Width           =   2835
         _ExtentX        =   5001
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
      Begin VB.CommandButton cmdF101No 
         Caption         =   "..."
         Height          =   315
         Left            =   3615
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   225
         Width           =   375
      End
      Begin EMS.SmartTextBox txtReason 
         Height          =   315
         Left            =   8595
         TabIndex        =   6
         Top             =   580
         Width           =   2940
         _ExtentX        =   5186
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
      Begin EMS.SmartTextBox txtInform 
         Height          =   315
         Left            =   7260
         TabIndex        =   2
         Top             =   225
         Width           =   4275
         _ExtentX        =   7541
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtSubject 
         Height          =   315
         Left            =   1680
         TabIndex        =   3
         Top             =   580
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   1680
         TabIndex        =   0
         Top             =   225
         Width           =   1905
         _ExtentX        =   3360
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   4770
         TabIndex        =   1
         Top             =   225
         Width           =   1000
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtVatRate 
         Height          =   315
         Left            =   6210
         TabIndex        =   5
         Top             =   580
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายการจัดซื้อ"
         Height          =   3225
         Left            =   120
         TabIndex        =   55
         Top             =   2940
         Width           =   11460
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10025
            TabIndex        =   113
            Top             =   2775
            Width           =   1300
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2070
            Left            =   120
            TabIndex        =   23
            Top             =   240
            Width           =   11205
            _ExtentX        =   19764
            _ExtentY        =   3651
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSA13.frx":0018
            FormatStyle(2)  =   "frmEMSSA13.frx":0174
            FormatStyle(3)  =   "frmEMSSA13.frx":0224
            FormatStyle(4)  =   "frmEMSSA13.frx":02D8
            FormatStyle(5)  =   "frmEMSSA13.frx":03B0
            FormatStyle(6)  =   "frmEMSSA13.frx":0468
            FormatStyle(7)  =   "frmEMSSA13.frx":0548
            ImageCount      =   0
            PrinterProperties=   "frmEMSSA13.frx":0568
         End
         Begin EMS.SmartTextBox txtTotalAmount 
            Height          =   315
            Left            =   10020
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   2400
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtTotalAmountNoVat 
            Height          =   315
            Left            =   7485
            TabIndex        =   76
            TabStop         =   0   'False
            Top             =   2400
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxValue        =   9999999
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtQuotationPrice 
            Height          =   315
            Left            =   7470
            TabIndex        =   114
            Top             =   2775
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtTotalQuotationPrice 
            Height          =   315
            Left            =   8610
            TabIndex        =   115
            TabStop         =   0   'False
            Top             =   2775
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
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
         Begin EMS.SmartTextBox txtOfficeMatName 
            Height          =   315
            Left            =   2790
            TabIndex        =   116
            TabStop         =   0   'False
            Top             =   2400
            Width           =   2805
            _ExtentX        =   4948
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOfficeMatCode 
            Height          =   315
            Left            =   1260
            TabIndex        =   117
            TabStop         =   0   'False
            Top             =   2400
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   4800
            TabIndex        =   118
            TabStop         =   0   'False
            Top             =   2775
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
            InputStyle      =   1
            MaxValue        =   999999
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
         Begin EMS.SmartTextBox txtMatMakeName 
            Height          =   315
            Left            =   2070
            TabIndex        =   150
            TabStop         =   0   'False
            Top             =   2775
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtMatMakeCode 
            Height          =   315
            Left            =   1260
            TabIndex        =   151
            TabStop         =   0   'False
            Top             =   2775
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   870
            TabIndex        =   152
            Top             =   2835
            Width           =   300
         End
         Begin VB.Label lblQuotationPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาที่สืบทราบ หน่วยละ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5760
            TabIndex        =   121
            Top             =   2835
            Width           =   1650
         End
         Begin VB.Label lblOfficeMatCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   210
            TabIndex        =   120
            Top             =   2460
            Width           =   960
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000009&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   119
            Top             =   2835
            Width           =   495
         End
         Begin VB.Label lblTotalAmountNoVat 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาสินค้า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6675
            TabIndex        =   77
            Top             =   2460
            Width           =   735
         End
         Begin VB.Label lblTotalAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมเป็นเงิน"
            Height          =   195
            Left            =   9090
            TabIndex        =   57
            Top             =   2460
            Width           =   855
         End
      End
      Begin VB.Label lblVatRate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6570
         TabIndex        =   75
         Top             =   640
         Width           =   120
      End
      Begin VB.Label lblVatType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ภาษี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3045
         TabIndex        =   74
         Top             =   640
         Width           =   300
      End
      Begin VB.Label lblReqStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ - "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   10935
         TabIndex        =   73
         Top             =   1005
         Width           =   600
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   4410
         TabIndex        =   58
         Top             =   285
         Width           =   315
      End
      Begin VB.Label lblReason 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เหตุผลที่ขออนุมัติซื้อ/จ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6825
         TabIndex        =   38
         Top             =   640
         Width           =   1695
      End
      Begin VB.Label lblInform 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เรียน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6825
         TabIndex        =   37
         Top             =   285
         Width           =   390
      End
      Begin VB.Label lblSubject 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เรื่อง ขออนุมัติซื้อ/จ้าง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   36
         Top             =   640
         Width           =   1485
      End
      Begin VB.Label lblF101No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ / ขอจ้างเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   90
         TabIndex        =   35
         Top             =   285
         Width           =   1515
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10415
      TabIndex        =   32
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10415
      TabIndex        =   33
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdRequestReserve 
      Caption         =   "ส่งกันงบฯ"
      Height          =   375
      Left            =   7995
      TabIndex        =   91
      Top             =   6660
      Width           =   1395
   End
   Begin VB.CommandButton cmdCancelRequestReserve 
      Caption         =   "ยกเลิกส่งกันงบฯ"
      Height          =   375
      Left            =   7995
      TabIndex        =   148
      Top             =   6660
      Width           =   1395
   End
   Begin VB.CommandButton cmdPrintAttachment 
      Caption         =   "พิมพ์ใบแนบ"
      Height          =   375
      Left            =   6665
      TabIndex        =   149
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearchF102 
      Caption         =   "ใบเบิก"
      Height          =   375
      Left            =   7755
      TabIndex        =   30
      Top             =   6660
      Width           =   1300
   End
End
Attribute VB_Name = "frmEMSSA13"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA13"
Private Const SCREEN_ID = "EMSSA13"
Private Const TITLE_NAME = "การขอจัดซื้อ / จ้างภายในหน่วยงาน (พ.1-01)"

Public Event UnloadForm()

Private Enum GCOL
   C_SEQUENCE
   C_QUANTITY
   C_UNIT_SHORT_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_LAST_PRICE_DATE
   C_LAST_PRICE
   C_QUOTATION_PRICE
   C_TOTAL_QUOTATION_PRICE
   C_OFFICE_MAT_ID
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_NAME
   C_OFFICE_MAT_MAKE_ID
   C_OFFICE_MAT_MAKE_CODE
   C_OFFICE_MAT_MAKE_NAME
   C_TMP_LAST_PRICE
   C_TMP_LAST_PRICE_NOVAT
   C_COUNT
End Enum

Private Enum GCOL_FOR_BUY
   C_F102_NO
   C_F102_DATE
   C_STATUS
   C_F102_ID
   C_COUNT
End Enum

Public Enum COL_CBO_PROCURE_METHOD
   C_PROCURE_METHOD
   C_PROCURE_METHOD_DESC
   C_COUNT
End Enum

Private Const TAB_MAIN_NAME As String = "จัดซื้อ/จัดจ้าง"
Private Const TAB_SIGN_NAME As String = "ผู้ลงนาม"
Private Const TAB_REMARK_NAME As String = "หมายเหตุ"
Private Const TAB_COMMITTEE_NAME As String = "คณะกรรมการตรวจรับพัสดุ"
Private Const TAB_COMMITTEE_G1_NAME As String = "คณะกรรมการประเมินราคากลาง"

Private Const CBO_VAT_TYPE_INCLUDE_VAT As Integer = 0
Private Const CBO_VAT_TYPE_EXCLUDE_VAT As Integer = 1
Private Const CBO_VAT_TYPE_NO_VAT As Integer = 2

Private Const CBO_F101_REQ_TYPE_REC_PAY As Integer = 0
Private Const CBO_F101_REQ_TYPE_STOCK As Integer = 1

Private Const CBO_PROCURE_METHOD_DEAL As Integer = 0
Private Const CBO_PROCURE_METHOD_QUATATION As Integer = 1

Private Const CBO_EXPECT_DATE_TYPE_W As Integer = 0
Private Const CBO_EXPECT_DATE_TYPE_N As Integer = 1

Private Const CBO_COMMITTEE1_RES_A As Integer = 0
Private Const CBO_COMMITTEE1_RES_C As Integer = 1
Private Const CBO_COMMITTEE2_RES_B As Integer = 0
Private Const CBO_COMMITTEE3_RES_B As Integer = 0

Private Const CBO_MODULE_PRICE  As Integer = 0
Private Const CBO_MODULE_PRICE_QUALITY  As Integer = 1

Private Const CA_TAB_MAIN As Integer = 0
Private Const CA_TAB_SIGN As Integer = 1
Private Const CA_TAB_REMARK As Integer = 2
Private Const CA_TAB_COMMITTEE As Integer = 3
Private Const CA_TAB_COMMITTEE_G1 As Integer = 4

Private Const CA_F101_DATE As Integer = 0
Private Const CA_PROPOSE_DATE As Integer = 1
Private Const CA_CONTROL_BUDGET_DATE As Integer = 2
Private Const CA_AUDIT_DATE As Integer = 3
Private Const CA_APPROVE_DATE As Integer = 4

Private Const SVO_UPD_ACC_STATUS_REQ_RESERVE As String = "A"
Private Const SVO_UPD_ACC_STATUS_CANCEL_REQ_RESERVE As String = "C"

Private Const FIELD_F101_NO As String = "F101_NO"

Private mcArray As CgrdArray
Private mCGridEx As CGridEX
Private mCArrayF102 As CgrdArray

Private WithEvents frmSearchF102 As frmEMSSA44
Attribute frmSearchF102.VB_VarHelpID = -1

Private mMainMode As Enum_ScrMode
Private mF101ID As String
Private mF101No As String
Private mF102ID() As String
Private mReqStatus As String
Private mDocStatus As String
Private mReqBgStep As String
Private mModulePrice As String
Private mProcureMethodDesc As String
Private mCArrayProcureMethod As CgrdArray
Private mVAT_TYPE As String

Private Sub cboProcureMethod_click()
On Error GoTo ErrHandle

   Call SetChkReqBGStep_VisibleEnable(cboProcureMethod.Enabled)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboProcureMethod_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRemark_Click(Index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then Exit Sub
  
   If cboProcureMethod.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, lblProcureMethod.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   Dim frm As frmEMSS647s
   Set frm = New frmEMSS647s
   If mCArrayProcureMethod.ItemCount > 0 And cboProcureMethod.listindex > -1 Then
      frm.gProcuteMethod = mCArrayProcureMethod(cboProcureMethod.listindex + 1, COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)
      frm.gProcuteMethodName = mCArrayProcureMethod(cboProcureMethod.listindex + 1, COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC)
   End If

   Load frm
   frm.Show vbModal
   If frm.Choose Then
      Select Case Index
        Case 0: txtRemark1.Text = frm.gRemark
        Case 1: txtRemark2.Text = frm.gRemark
        Case 2: txtRemark3.Text = frm.gRemark
        Case 3: txtRemark4.Text = frm.gRemark
        Case 4: txtRemark5.Text = frm.gRemark
      End Select
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRemark_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                           Property                                                   ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   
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

   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mLock = Nothing
   Set mcArray = Nothing
   Set mCGridEx = Nothing
   Set mCArrayF102 = Nothing
   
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

Private Sub frmSearchF102_CallService(isOK As Boolean, pCArray As CgrdArray)
On Error GoTo ErrHandle

   isOK = False
   
   Set mCArrayF102 = New CgrdArray
   Call CloneCGridArray(pCArray, mCArrayF102)
   
   If Not GetF102ForBuy() Then
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetail
   
   isOK = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmSearchF102_CallService")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearData
   Call SetSmartTab(CA_TAB_MAIN)
   
   mMainMode = Add
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtF101No.Enabled And txtF101No.Visible Then
      txtF101No.SetFocus
   End If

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mMainMode = Edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtF101No.Enabled And txtF101No.Visible Then
      txtF101No.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_DELETE) Then
      GoTo BEFORE_EXIT
   End If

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRptEMSFA04
   
   Set frmPrev = New frmPreview
   Set clsRpt = New clsRptEMSFA04
   Load frmPrev
   Set clsRpt.P_VSP = frmPrev.mSVSP
   clsRpt.P_F101_ID = mF101ID
   
   If Not clsRpt.Preview Then
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(frmPrev, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mVSP Is Nothing Then Set mVSP = Nothing
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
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

Private Sub cmdPrintAttachment_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   '#############  Load Form Report Type ################
   Dim frmReportType As frmEMSSA13p
   Set frmReportType = New frmEMSSA13p
   frmReportType.Show vbModal
   
   If Not frmReportType.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   If frmReportType.P_DATA_FLAG = "G" Then
      Call PreviewRptEMSFA08
   ElseIf frmReportType.P_DATA_FLAG = "T" Then
      Call PreviewRptEMSFA07
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintAttachment_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub PreviewRptEMSFA08()
   Dim mVSP As SVSP
   Dim mReport As clsRptEMSFA08
   Set mReport = New clsRptEMSFA08

   Load frmPreview
   
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP

   mReport.P_F101_ID = mF101ID

   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   End If

BEFORE_EXIT:
   If Not mVSP Is Nothing Then Set mVSP = Nothing
   If Not mReport Is Nothing Then Set mReport = Nothing

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreviewRptEMSFA08")
   Err.Raise gErrhandler.LastErrNo, "PreviewRptEMSFA08", gErrhandler.LastErrMsg
End Sub

Private Sub PreviewRptEMSFA07()
Dim mclsArray As clsReport
Dim errcode As Long

   Load frmPreview
   Set mclsArray = New clsRptEMSFA07

   Set mclsArray.VSPrinter = frmPreview.mSVSP

   Call mclsArray.AddParam(mF101ID, "F101_ID")
     
   '############# Preview Report ################
   If Not mclsArray.Previews(errcode) Then GoTo BEFORE_EXIT
   '############# Show Report ################
   
   Call Openform_Child(frmPreview, frmMain.hwnd, False)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mclsArray Is Nothing Then Set mclsArray = Nothing

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreviewRptEMSFA07")
   Err.Raise gErrhandler.LastErrNo, "PreviewRptEMSFA07", gErrhandler.LastErrMsg
End Sub

Private Sub cmdRequestReserve_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_CONFIRM) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRequestReserve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelRequestReserve_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_CANCEL_CONFIRM) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelRequestReserve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchF102_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If cboReqType.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, lblReqType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If cboReqType.Enabled And cboReqType.Visible Then
         cboReqType.SetFocus
      End If
      mLock.LockUI
      GoTo BEFORE_EXIT
   End If

   If Not ListF102ForBuy() Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF102_Click")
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
   
   Select Case mMainMode
      Case Add
         If Not ExecuteData(EX_INSERT) Then
            GoTo BEFORE_EXIT
         End If
         
      Case Edit
         If Not ExecuteData(EX_UPDATE) Then
            GoTo BEFORE_EXIT
         End If
         
   End Select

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
   
   Select Case mMainMode
      Case Add
         Call ClearData
         mMainMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
      Case Edit
         txtF101No.Text = mF101No
         Call ClearData(True)
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
   End Select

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   RaiseEvent UnloadForm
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetailData Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode = Add Then
      If Not CheckStockF101 Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   mcArray(grdData.row, GCOL.C_QUOTATION_PRICE) = txtQuotationPrice.Text
   mcArray(grdData.row, GCOL.C_TOTAL_QUOTATION_PRICE) = Format_Number(CDbl(txtQuotationPrice.Text) * CDbl(mcArray(grdData.row, GCOL.C_QUANTITY)))
   
   Call mCGridEx.RefreshRowIndex(grdData.row)
   Call CalculateTotalAmount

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

Private Sub cmdF101No_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF101No_Click")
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
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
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


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboApproveName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtApprovePos.Text = cboApproveName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApproveName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtApprovePos.Text = cboApproveName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAuditName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtAuditPos.Text = cboAuditName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAuditName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtAuditPos.Text = cboAuditName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAuditName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee1G1Name_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee1G1Pos.Text = cboCommittee1G1Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee1G1Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee1G1Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee1G1Pos.Text = cboCommittee1G1Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee1G1Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee1Name_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee1Pos.Text = cboCommittee1Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee1Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee1Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee1Pos.Text = cboCommittee1Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee1Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee1Res_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee1Res_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee2G1Name_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee2G1Pos.Text = cboCommittee2G1Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee2G1Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee2G1Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee2G1Pos.Text = cboCommittee2G1Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee2G1Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee2Name_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee2Pos.Text = cboCommittee2Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee2Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee2Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee2Pos.Text = cboCommittee2Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee2Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee3G1Name_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee3G1Pos.Text = cboCommittee3G1Name.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee3G1Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee3G1Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee3G1Pos.Text = cboCommittee3G1Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee3G1Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee3Name_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee3Pos.Text = cboCommittee3Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee3Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee3Name_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtCommittee3Pos.Text = cboCommittee3Name.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee3Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboControlBudgetName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtControlBudgetPos.Text = cboControlBudgetName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboControlBudgetName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboControlBudgetName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtControlBudgetPos.Text = cboControlBudgetName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboControlBudgetName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboProposeName_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtProposePos.Text = cboProposeName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboProposeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboProposeName_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtProposePos.Text = cboProposeName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboProposeName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboVatType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not AccValidate_Date(mskDate(CA_F101_DATE).Text, lblDate(CA_F101_DATE).Caption, False, True) Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboVatType.listindex
      Case CBO_VAT_TYPE_INCLUDE_VAT, CBO_VAT_TYPE_EXCLUDE_VAT
         If Len(txtVatRate.Text) = 0 Then
            If Not GetVat Then
               GoTo BEFORE_EXIT
            End If
         ElseIf CLng(txtVatRate.Text) = 0 Then
            If Not GetVat Then
               GoTo BEFORE_EXIT
            End If
         End If
         
         txtVatRate.Locked = False
      Case CBO_VAT_TYPE_NO_VAT
         txtVatRate.Text = ""
         txtVatRate.Locked = True
   End Select
   
   Call CalculateTotalAmount
   Call RefreshLastPrice
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboVatType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetSmartTab(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData(True)
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF101No.Text, lblF101No.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_MAIN)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuotationPrice_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call CalculateQuotationPrice
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtQuotationPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtVatRate_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call CalculateTotalAmount
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtVatRate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mcArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 8, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 14, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซื้อครั้งหลังสุด", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อครั้งหลังสุด", 13, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ", 13, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่สืบทราบ (รวม)", 14, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TMP_LAST_PRICE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TMP_LAST_PRICE_NO_VAT", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mcArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mcArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboProposeName.Clone = gCboOfficer
   cboProposeName.LockLevel = cbsOffice
   
   cboControlBudgetName.Clone = gCboOfficer
   cboControlBudgetName.LockLevel = cbsOffice
   
   cboAuditName.Clone = gCboOfficer
   cboAuditName.LockLevel = cbsOffice
   
   cboApproveName.Clone = gCboOfficer
   cboApproveName.LockLevel = cbsOffice
   
   cboCommittee1Name.Clone = gCboOfficer
   cboCommittee1Name.LockLevel = cbsOffice
   
   cboCommittee2Name.Clone = gCboOfficer
   cboCommittee2Name.LockLevel = cbsOffice
   
   cboCommittee3Name.Clone = gCboOfficer
   cboCommittee3Name.LockLevel = cbsOffice
   
   cboCommittee1G1Name.Clone = gCboOfficer
   cboCommittee1G1Name.LockLevel = cbsOffice
   
   cboCommittee2G1Name.Clone = gCboOfficer
   cboCommittee2G1Name.LockLevel = cbsOffice
   
   cboCommittee3G1Name.Clone = gCboOfficer
   cboCommittee3G1Name.LockLevel = cbsOffice
   
   txtVatRate.InputStyle = eNumberHasComma
   txtExpectPrice.InputStyle = eCurrency
   txtExpectDate.InputStyle = eNumberHasComma
   txtQuotationPrice.InputStyle = eCurrency
   
   txtTotalAmountNoVat.alignment = vbRightJustify
   txtTotalAmount.alignment = vbRightJustify
   txtQUANTITY.alignment = vbRightJustify
   txtTotalQuotationPrice.alignment = vbRightJustify
   
   txtF101No.MaxLength = 20
   txtInform.MaxLength = 50
   txtSubject.MaxLength = 50
   txtReason.MaxLength = 250
   txtProcureReason.MaxLength = 80
   txtProposePos.MaxLength = 100
   txtControlBudgetPos.MaxLength = 100
   txtAuditPos.MaxLength = 100
   txtApprovePos.MaxLength = 100
   txtRemark1.MaxLength = 120
   txtRemark2.MaxLength = 120
   txtRemark3.MaxLength = 120
   txtRemark4.MaxLength = 120
   txtRemark5.MaxLength = 250
   txtCommittee1Pos.MaxLength = 100
   txtCommittee2Pos.MaxLength = 100
   txtCommittee3Pos.MaxLength = 100
   txtCommittee1G1Pos.MaxLength = 100
   txtCommittee2G1Pos.MaxLength = 100
   txtCommittee3G1Pos.MaxLength = 100
   
   txtVatRate.MaxValue = 99
   txtExpectPrice.MaxValue = 9999999999999.99
   txtExpectDate.MaxValue = 999
   txtQuotationPrice.MaxValue = 9999999999999.99
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtF101No.tabIndex = Index
   Index = Index + 1
   cmdF101No.tabIndex = Index
   Index = Index + 1
   mskDate(CA_F101_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F101_DATE).tabIndex = Index
   Index = Index + 1
   txtInform.tabIndex = Index
   Index = Index + 1
   txtSubject.tabIndex = Index
   Index = Index + 1
   cboVatType.tabIndex = Index
   Index = Index + 1
   txtVatRate.tabIndex = Index
   Index = Index + 1
   txtReason.tabIndex = Index
   Index = Index + 1
   SmartTab.tabIndex = Index
   Index = Index + 1
   cboReqType.tabIndex = Index
   Index = Index + 1
   cboProcureMethod.tabIndex = Index
   Index = Index + 1
   txtProcureRefNo.tabIndex = Index
   Index = Index + 1
   txtProcureReason.tabIndex = Index
   Index = Index + 1
   cboModule.tabIndex = Index
   Index = Index + 1
   txtExpectPrice.tabIndex = Index
   Index = Index + 1
   txtExpectDate.tabIndex = Index
   Index = Index + 1
   cboExpectDateType.tabIndex = Index
   Index = Index + 1
   cboProposeName.tabIndex = Index
   Index = Index + 1
   txtProposePos.tabIndex = Index
   Index = Index + 1
   mskDate(CA_PROPOSE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_PROPOSE_DATE).tabIndex = Index
   Index = Index + 1
   cboControlBudgetName.tabIndex = Index
   Index = Index + 1
   txtControlBudgetPos.tabIndex = Index
   Index = Index + 1
   mskDate(CA_CONTROL_BUDGET_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_CONTROL_BUDGET_DATE).tabIndex = Index
   Index = Index + 1
   cboAuditName.tabIndex = Index
   Index = Index + 1
   txtAuditPos.tabIndex = Index
   Index = Index + 1
   mskDate(CA_AUDIT_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_AUDIT_DATE).tabIndex = Index
   Index = Index + 1
   cboApproveName.tabIndex = Index
   Index = Index + 1
   txtApprovePos.tabIndex = Index
   Index = Index + 1
   mskDate(CA_APPROVE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_APPROVE_DATE).tabIndex = Index
   Index = Index + 1
   txtRemark1.tabIndex = Index
   Index = Index + 1
   cmdRemark(0).tabIndex = Index
   Index = Index + 1
   txtRemark2.tabIndex = Index
   Index = Index + 1
   cmdRemark(1).tabIndex = Index
   Index = Index + 1
   txtRemark3.tabIndex = Index
   Index = Index + 1
   cmdRemark(2).tabIndex = Index
   Index = Index + 1
   txtRemark4.tabIndex = Index
   Index = Index + 1
   cmdRemark(3).tabIndex = Index
   Index = Index + 1
   txtRemark5.tabIndex = Index
   Index = Index + 1
   cmdRemark(4).tabIndex = Index
   Index = Index + 1
   cboCommittee1Name.tabIndex = Index
   Index = Index + 1
   txtCommittee1Pos.tabIndex = Index
   Index = Index + 1
   cboCommittee1Res.tabIndex = Index
   Index = Index + 1
   cboCommittee2Name.tabIndex = Index
   Index = Index + 1
   txtCommittee2Pos.tabIndex = Index
   Index = Index + 1
   cboCommittee2Res.tabIndex = Index
   Index = Index + 1
   cboCommittee3Name.tabIndex = Index
   Index = Index + 1
   txtCommittee3Pos.tabIndex = Index
   Index = Index + 1
   cboCommittee3Res.tabIndex = Index
   Index = Index + 1
   cboCommittee1G1Name.tabIndex = Index
   Index = Index + 1
   txtCommittee1G1Pos.tabIndex = Index
   Index = Index + 1
   cboCommittee2G1Name.tabIndex = Index
   Index = Index + 1
   txtCommittee2G1Pos.tabIndex = Index
   Index = Index + 1
   cboCommittee3G1Name.tabIndex = Index
   Index = Index + 1
   txtCommittee3G1Pos.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   txtOfficeMatCode.tabIndex = Index
   Index = Index + 1
   txtOfficeMatName.tabIndex = Index
   Index = Index + 1
   txtTotalAmountNoVat.tabIndex = Index
   Index = Index + 1
   txtTotalAmount.tabIndex = Index
   Index = Index + 1
   txtQUANTITY.tabIndex = Index
   Index = Index + 1
   txtQuotationPrice.tabIndex = Index
   Index = Index + 1
   txtTotalQuotationPrice.tabIndex = Index
   Index = Index + 1
   cmdEditDetail.tabIndex = Index
   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   cmdRequestReserve.tabIndex = Index
   Index = Index + 1
   cmdCancelRequestReserve.tabIndex = Index
   Index = Index + 1
   cmdSearchF102.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdF101No.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdPrintAttachment.tag = "PRINT_ATTACHMENT"
   cmdRequestReserve.tag = "REQ_RESERVE"
   cmdCancelRequestReserve.tag = "CANCEL_REQ_RESERVE"
   
   Call InitForm_Style(Me)
   
   Set mCArrayF102 = New CgrdArray
   Call mCArrayF102.init(GCOL_FOR_BUY.C_COUNT)
   
   SmartTab.AddMenu TAB_MAIN_NAME
   SmartTab.AddMenu TAB_SIGN_NAME
   SmartTab.AddMenu TAB_REMARK_NAME
   SmartTab.AddMenu TAB_COMMITTEE_NAME
   SmartTab.AddMenu TAB_COMMITTEE_G1_NAME
   SmartTab.ShowMenu
   Call SetSmartTab(CA_TAB_MAIN)
   
   cboVatType.Clear
   cboVatType.AddItem VAT_TYPE_INCLUDE_VAT_DESC
   cboVatType.AddItem VAT_TYPE_EXCLUDE_VAT_DESC
   cboVatType.AddItem VAT_TYPE_NO_VAT_DESC
   cboVatType.listindex = -1
   
   cboReqType.Clear
   cboReqType.AddItem F101_REQ_TYPE_REC_PAY_DESC
   cboReqType.AddItem F101_REQ_TYPE_STOCK_DESC
   cboReqType.listindex = -1

   Set mCArrayProcureMethod = New CgrdArray
   Call mCArrayProcureMethod.init(COL_CBO_PROCURE_METHOD.C_COUNT)
   mCArrayProcureMethod.Clear

   cboProcureMethod.Clear
   'cboProcureMethod.AddItem PROCURE_METHOD_DEAL_DESC
   'cboProcureMethod.AddItem PROCURE_METHOD_QUATATION_DESC
   'cboProcureMethod.AddItem ("ประกาศเชิญชวนทั่วไป (E-market)")
   'cboProcureMethod.AddItem ("ประกาศเชิญชวนทั่วไป (E-bidding)")
   'cboProcureMethod.AddItem ("ประกาศเชิญชวนทั่วไป (สอบราคา)")
   'cboProcureMethod.AddItem ("คัดเลือก")
   'cboProcureMethod.AddItem ("เฉพาะเจาะจง")
   Call LoadCboProcureMethod(cboProcureMethod, mCArrayProcureMethod, "B", , False)
   cboProcureMethod.listindex = -1

   cboExpectDateType.Clear
   cboExpectDateType.AddItem EXPECT_DATE_TYPE_W_DESC
   cboExpectDateType.AddItem EXPECT_DATE_TYPE_N_DESC
   cboExpectDateType.listindex = -1
   
   cboCommittee1Res.Clear
   cboCommittee1Res.AddItem COMMITTEE_RES_A_DESC
   cboCommittee1Res.AddItem COMMITTEE_RES_C_DESC
   cboCommittee1Res.listindex = -1
   
   cboCommittee2Res.Clear
   cboCommittee2Res.AddItem COMMITTEE_RES_B_DESC
   cboCommittee2Res.listindex = -1
   
   cboCommittee3Res.Clear
   cboCommittee3Res.AddItem COMMITTEE_RES_B_DESC
   cboCommittee3Res.listindex = -1
   
   cboModule.Clear
   cboModule.AddItem MODULE_PRICE_DESC
   cboModule.AddItem MODULE_PRICE_QUALITY_DESC
   cboModule.listindex = -1

   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Public Function LoadCboProcureMethod(cbo As ComboBox, ByRef outArray As CgrdArray, Optional pServiceOption As String = "", Optional pProcureMethod As String = "", Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim mArray As CgrdArray
   Dim pData() As String
   Set mArray = New CgrdArray
   Call mArray.init(COL_CBO_PROCURE_METHOD.C_COUNT)
   Call cbo.Clear

   Set outArray = New CgrdArray
   Call outArray.init(COL_CBO_PROCURE_METHOD.C_COUNT)
   outArray.Clear

   LoadCboProcureMethod = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", pServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PROCURE_METHOD", pProcureMethod) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E6_LstProcureMethod", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL_CBO_PROCURE_METHOD.C_COUNT, rcode)
   Call cls.SetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD, "PROCURE_METHOD")
   Call cls.SetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC, "PROCURE_METHOD_DESC")

   For i = 1 To Rowcount
      ReDim pData(COL_CBO_PROCURE_METHOD.C_COUNT) As String
      pData(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC) = cls.GetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC)
      pData(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD) = cls.GetValue(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)

      cbo.AddItem pData(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD_DESC)
      mArray.Add pData
   Next i

   Call CloneMarray(mArray, outArray)

   LoadCboProcureMethod = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "LoadCboProcureMethod", gErrhandler.LastErrMsg
End Function

Private Sub ClearData(Optional ByVal pClearOption As Boolean = False)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If pClearOption Then
            If obj.Name <> txtF101No.Name Then
               obj.Text = ""
               obj.tag = ""
               obj.id = ""
            End If
         Else
            obj.Text = ""
            obj.tag = ""
            obj.id = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
         obj.tag = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = Unchecked
      End If
   Next
   
   mReqStatus = ""
   lblReqStatus.Caption = ""
   
   mcArray.Clear
   mCGridEx.Rebind
   mCArrayF102.Clear

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle
   
   txtOfficeMatCode.Text = ""
   txtOfficeMatName.Text = ""
   txtMatMakeCode.Text = ""
   txtMatMakeName.Text = ""
   txtTotalAmountNoVat.Text = ""
   txtTotalAmount.Text = ""
   txtQUANTITY.Text = ""
   txtQuotationPrice.Text = ""
   txtTotalQuotationPrice.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtOfficeMatCode.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_CODE)
   txtOfficeMatName.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_NAME)
   txtMatMakeCode.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_CODE)
   txtMatMakeName.Text = mcArray(grdData.row, GCOL.C_OFFICE_MAT_MAKE_NAME)
   txtQUANTITY.Text = mcArray(grdData.row, GCOL.C_QUANTITY)
   If Len(mcArray(grdData.row, GCOL.C_QUOTATION_PRICE)) <> 0 Then
      txtQuotationPrice.Text = mcArray(grdData.row, GCOL.C_QUOTATION_PRICE)
   Else
      txtQuotationPrice.Text = mcArray(grdData.row, GCOL.C_LAST_PRICE)
   End If
   
   Call CalculateQuotationPrice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frmSearch As frmEMSSA45
   
   Set frmSearch = New frmEMSSA45
   Load frmSearch
   frmSearch.Show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtF101No.Text = frmSearch.P_F101_NO
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_MAIN)
   
BEFORE_EXIT:
   If Not frmSearch Is Nothing Then Unload frmSearch: Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Sub SetSmartTab(Index As Integer)
On Error GoTo ErrHandle
   
   SmartTab.Click_Tab (Index)
   
   Select Case Index
      Case CA_TAB_MAIN
         fraTab(CA_TAB_MAIN).Visible = True
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_COMMITTEE).Visible = False
         fraTab(CA_TAB_COMMITTEE_G1).Visible = False
         
      Case CA_TAB_SIGN
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_SIGN).Visible = True
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_COMMITTEE).Visible = False
         fraTab(CA_TAB_COMMITTEE_G1).Visible = False
         
      Case CA_TAB_REMARK
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_REMARK).Visible = True
         fraTab(CA_TAB_COMMITTEE).Visible = False
         fraTab(CA_TAB_COMMITTEE_G1).Visible = False
         
      Case CA_TAB_COMMITTEE
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_COMMITTEE).Visible = True
         fraTab(CA_TAB_COMMITTEE_G1).Visible = False
         
      Case CA_TAB_COMMITTEE_G1
         fraTab(CA_TAB_MAIN).Visible = False
         fraTab(CA_TAB_SIGN).Visible = False
         fraTab(CA_TAB_REMARK).Visible = False
         fraTab(CA_TAB_COMMITTEE).Visible = False
         fraTab(CA_TAB_COMMITTEE_G1).Visible = True
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSmartTab")
   Err.Raise gErrhandler.LastErrNo, "SetSmartTab", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateTotalAmount()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim blnHasAmount As Boolean
   Dim dblAmount As Double
   Dim dblVatRate As Double
   
   If mcArray.ItemCount = 0 Then
      Call ClearSubData
      GoTo BEFORE_EXIT
   End If
   
   dblAmount = 0
   If Len(txtVatRate.Text) = 0 Then
      dblVatRate = 0
   Else
      dblVatRate = CDbl(txtVatRate.Text)
   End If
   
   blnHasAmount = False
   For i = 1 To mcArray.ItemCount
      If Len(mcArray(i, GCOL.C_TOTAL_QUOTATION_PRICE)) <> 0 Then
         blnHasAmount = True
         dblAmount = dblAmount + CDbl(mcArray(i, GCOL.C_TOTAL_QUOTATION_PRICE))
      End If
   Next i
   
   If blnHasAmount Then
      Select Case cboVatType.listindex
         Case CBO_VAT_TYPE_INCLUDE_VAT
            txtTotalAmount.Text = Format_Number(CStr(dblAmount))
            txtTotalAmountNoVat.Text = Format_Number((dblAmount * 100 / (100 + dblVatRate)))
         Case CBO_VAT_TYPE_EXCLUDE_VAT
            txtTotalAmount.Text = Format_Number(dblAmount + (dblAmount * (dblVatRate / 100)))
            txtTotalAmountNoVat.Text = Format_Number(dblAmount)
         Case CBO_VAT_TYPE_NO_VAT
            txtTotalAmount.Text = Format_Number(dblAmount)
            txtTotalAmountNoVat.Text = Format_Number(dblAmount)
         Case Else
            txtTotalAmount.Text = Format_Number(dblAmount)
            txtTotalAmountNoVat.Text = Format_Number(dblAmount)
      End Select
   Else
      txtTotalAmount.Text = ""
      txtTotalAmountNoVat.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateTotalAmount")
   Err.Raise gErrhandler.LastErrNo, "CalculateTotalAmount", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateQuotationPrice()
On Error GoTo ErrHandle
   
   If Len(txtQuotationPrice.Text) = 0 Or Len(txtQUANTITY.Text) = 0 Then
      txtTotalQuotationPrice.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtTotalQuotationPrice.Text = Format_Number(CDbl(txtQuotationPrice.Text) * CDbl(txtQUANTITY.Text))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateQuotationPrice")
   Err.Raise gErrhandler.LastErrNo, "CalculateQuotationPrice", gErrhandler.LastErrMsg
End Sub

Private Sub RefreshLastPrice()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim sLast_price As String
   Dim sTmp_Last_price As String

   If mcArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mcArray.ItemCount
      Select Case cboVatType.listindex
         Case CBO_VAT_TYPE_INCLUDE_VAT
            sTmp_Last_price = mcArray(i, GCOL.C_TMP_LAST_PRICE)
            
            If mMainMode = Edit Then
               sLast_price = mcArray(i, GCOL.C_LAST_PRICE)
               If CDbl(Format_Number(sLast_price)) = CDbl(Format_Number(sTmp_Last_price)) And mVAT_TYPE = VAT_TYPE_NO_VAT Then
                  sTmp_Last_price = Format_Number((CDbl(sTmp_Last_price) + ((CDbl(sTmp_Last_price) * CDbl(txtVatRate.Text)) / 100)), 2, True)
               End If
            End If
            
            mcArray(i, GCOL.C_LAST_PRICE) = sTmp_Last_price
         Case CBO_VAT_TYPE_EXCLUDE_VAT, CBO_VAT_TYPE_NO_VAT
            mcArray(i, GCOL.C_LAST_PRICE) = mcArray(i, GCOL.C_TMP_LAST_PRICE_NOVAT)
      End Select
   Next i
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshLastPrice")
   Err.Raise gErrhandler.LastErrNo, "RefreshLastPrice", gErrhandler.LastErrMsg
End Sub

Private Sub SetChkReqBGStep_VisibleEnable(pEnable As Boolean)
On Error GoTo ErrHandle

   chkReqBgStep.Enabled = True And pEnable
   If mCArrayProcureMethod.ItemCount > 0 And cboProcureMethod.listindex >= 0 Then
      Select Case mCArrayProcureMethod((cboProcureMethod.listindex + 1), COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)
      Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING _
               , PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
         chkReqBgStep.Visible = True
      Case Else
         chkReqBgStep.Visible = False
      End Select
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetChkReqBGStep_VisibleEnable")
   Err.Raise gErrhandler.LastErrNo, "SetChkReqBGStep_VisibleEnable", gErrhandler.LastErrMsg
End Sub

Private Function GetReqBgStep() As Boolean
On Error GoTo ErrHandle
Dim pValue As Boolean

   If mCArrayProcureMethod.ItemCount > 0 And cboProcureMethod.listindex >= 0 Then
      Select Case mCArrayProcureMethod((cboProcureMethod.listindex + 1), COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)
      Case PROCURE_METHOD_QUATATION, PROCURE_METHOD_E_BIDDING _
               , PROCURE_METHOD_NEGOTIATION, PROCURE_METHOD_CHOOSE
         If chkReqBgStep.value <> 0 Then
            pValue = True
         Else
            pValue = False
         End If
      Case Else
         pValue = False
      End Select
   End If
   
   GetReqBgStep = pValue

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetReqBgStep")
   Err.Raise gErrhandler.LastErrNo, "GetReqBgStep", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   Dim cmdReqReservedEnable As Boolean
   Dim i As Integer

   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF101No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF101No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F101_DATE).ForeColor = CONST_TEXT_BLACK
         lblInform.ForeColor = CONST_TEXT_BLACK
         lblSubject.ForeColor = CONST_TEXT_BLACK
         lblVatType.ForeColor = CONST_TEXT_BLACK
         lblReason.ForeColor = CONST_TEXT_BLACK
         fraReqType.ForeColor = CONST_TEXT_BLACK
         lblProcureMethod.ForeColor = CONST_TEXT_BLACK
         lblExpectPrice.ForeColor = CONST_TEXT_BLACK
         lblExpectDate.ForeColor = CONST_TEXT_BLACK
         lblCommittee1Seq.ForeColor = CONST_TEXT_BLACK
         lblCommittee1Pos.ForeColor = CONST_TEXT_BLACK
         lblCommittee1Res.ForeColor = CONST_TEXT_BLACK
         lblCommittee2Seq.ForeColor = CONST_TEXT_BLACK
         lblCommittee2Pos.ForeColor = CONST_TEXT_BLACK
         lblCommittee2Res.ForeColor = CONST_TEXT_BLACK
         lblCommittee3Seq.ForeColor = CONST_TEXT_BLACK
         lblCommittee3Pos.ForeColor = CONST_TEXT_BLACK
         lblCommittee3Res.ForeColor = CONST_TEXT_BLACK
         lblQuotationPrice.ForeColor = CONST_TEXT_BLACK

         cboReqType.Enabled = False
         txtF101No.Locked = False
         grdData.Enabled = True

         cmdPrintAttachment.Visible = False
         cmdRequestReserve.Visible = False
         cmdCancelRequestReserve.Visible = False
         cmdSearchF102.Visible = False
         
         chkReqBgStep.Visible = False
         chkReqBgStep.Enabled = False
      
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF101No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF101No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F101_DATE).ForeColor = CONST_TEXT_BLACK
         lblInform.ForeColor = CONST_TEXT_BLACK
         lblSubject.ForeColor = CONST_TEXT_BLACK
         lblVatType.ForeColor = CONST_TEXT_BLACK
         lblReason.ForeColor = CONST_TEXT_BLACK
         fraReqType.ForeColor = CONST_TEXT_BLACK
         lblProcureMethod.ForeColor = CONST_TEXT_BLACK
         lblExpectPrice.ForeColor = CONST_TEXT_BLACK
         lblExpectDate.ForeColor = CONST_TEXT_BLACK
         lblCommittee1Seq.ForeColor = CONST_TEXT_BLACK
         lblCommittee1Pos.ForeColor = CONST_TEXT_BLACK
         lblCommittee1Res.ForeColor = CONST_TEXT_BLACK
         lblCommittee2Seq.ForeColor = CONST_TEXT_BLACK
         lblCommittee2Pos.ForeColor = CONST_TEXT_BLACK
         lblCommittee2Res.ForeColor = CONST_TEXT_BLACK
         lblCommittee3Seq.ForeColor = CONST_TEXT_BLACK
         lblCommittee3Pos.ForeColor = CONST_TEXT_BLACK
         lblCommittee3Res.ForeColor = CONST_TEXT_BLACK
         lblQuotationPrice.ForeColor = CONST_TEXT_BLACK

         cboReqType.Enabled = False
         txtF101No.Locked = False
         grdData.Enabled = True
         cmdPrintAttachment.Visible = True
         cmdPrintAttachment.Enabled = cBoolTag(cmdPrintAttachment.tag)
         cmdSearchF102.Visible = False
         
         Call SetChkReqBGStep_VisibleEnable(False)
         
         Select Case mReqStatus
            Case REQ_STATUS_REQUEST '--แก้ทั้งหมด
               cmdReqReservedEnable = (mReqBgStep = "N" And mDocStatus = "N")
               cmdRequestReserve.Visible = True
               cmdRequestReserve.Enabled = cBoolTag(cmdRequestReserve.tag) And cmdReqReservedEnable
               cmdCancelRequestReserve.Visible = False
               cmdCancelRequestReserve.Enabled = False
            Case REQ_STATUS_QUOTATION
               cmdReqReservedEnable = (mReqBgStep = "Y")
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               cmdRequestReserve.Visible = cmdReqReservedEnable
               cmdRequestReserve.Enabled = cBoolTag(cmdRequestReserve.tag) And cmdReqReservedEnable
               cmdCancelRequestReserve.Visible = True
               cmdCancelRequestReserve.Enabled = False
            Case REQ_STATUS_REQUEST_RESERVE '--แก้เฉพาะผู้ลงนาม
               cmdEdit.Enabled = True
               cmdDelete.Enabled = False
               cmdRequestReserve.Visible = False
               cmdRequestReserve.Enabled = False
               cmdCancelRequestReserve.Visible = True
               cmdCancelRequestReserve.Enabled = cBoolTag(cmdCancelRequestReserve.tag)
            Case Else '--ห้ามแก้
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               cmdRequestReserve.Visible = False
               cmdRequestReserve.Enabled = False
               cmdCancelRequestReserve.Visible = True
               cmdCancelRequestReserve.Enabled = False
         End Select
      
      ' ADD
      Case Add
         lblF101No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F101_DATE).ForeColor = CONST_TEXT_BLUE
         lblInform.ForeColor = CONST_TEXT_BLUE
         lblSubject.ForeColor = CONST_TEXT_BLUE
         lblVatType.ForeColor = CONST_TEXT_BLUE
         lblReason.ForeColor = CONST_TEXT_BLUE
         fraReqType.ForeColor = CONST_TEXT_BLUE
         lblProcureMethod.ForeColor = CONST_TEXT_BLUE
         lblExpectPrice.ForeColor = CONST_TEXT_BLUE
         lblExpectDate.ForeColor = CONST_TEXT_BLUE
         lblCommittee1Seq.ForeColor = CONST_TEXT_BLUE
         lblCommittee1Pos.ForeColor = CONST_TEXT_BLUE
         lblCommittee1Res.ForeColor = CONST_TEXT_BLUE
         Select Case cboCommittee1Res.listindex
            Case CBO_COMMITTEE1_RES_A
               lblCommittee2Seq.ForeColor = CONST_TEXT_BLUE
               lblCommittee2Pos.ForeColor = CONST_TEXT_BLUE
               lblCommittee2Res.ForeColor = CONST_TEXT_BLUE
               lblCommittee3Seq.ForeColor = CONST_TEXT_BLUE
               lblCommittee3Pos.ForeColor = CONST_TEXT_BLUE
               lblCommittee3Res.ForeColor = CONST_TEXT_BLUE
            Case CBO_COMMITTEE1_RES_C
               lblCommittee2Seq.ForeColor = CONST_TEXT_BLACK
               lblCommittee2Pos.ForeColor = CONST_TEXT_BLACK
               lblCommittee2Res.ForeColor = CONST_TEXT_BLACK
               lblCommittee3Seq.ForeColor = CONST_TEXT_BLACK
               lblCommittee3Pos.ForeColor = CONST_TEXT_BLACK
               lblCommittee3Res.ForeColor = CONST_TEXT_BLACK
         End Select
         If mcArray.ItemCount <> 0 Then
            lblQuotationPrice.ForeColor = CONST_TEXT_BLUE
         Else
            lblQuotationPrice.ForeColor = CONST_TEXT_BLACK
         End If
         
         txtF101No.Locked = False
         cmdF101No.Enabled = False
         mskDate(CA_F101_DATE).Enabled = True
         cmdDate(CA_F101_DATE).Enabled = True
         txtInform.Locked = False
         txtSubject.Locked = False
         cboVatType.Enabled = True
         txtVatRate.Locked = True
         txtReason.Locked = False
         cboModule.Enabled = True

         If Not mCArrayF102 Is Nothing Then
            If mCArrayF102.ItemCount > 0 Then
               cboReqType.Enabled = False
            Else
               cboReqType.Enabled = True
            End If
         Else
            cboReqType.Enabled = True
         End If

         cboProcureMethod.Enabled = True
         txtProcureReason.Locked = False
         txtExpectPrice.Locked = False
         txtExpectDate.Locked = False
         cboExpectDateType.Enabled = True
         
         Call SetChkReqBGStep_VisibleEnable(True)
         
         cboProposeName.Enabled = True
         txtProposePos.Locked = False
         mskDate(CA_PROPOSE_DATE).Enabled = True
         cmdDate(CA_PROPOSE_DATE).Enabled = True
         cboControlBudgetName.Enabled = True
         txtControlBudgetPos.Locked = False
         mskDate(CA_CONTROL_BUDGET_DATE).Enabled = True
         cmdDate(CA_CONTROL_BUDGET_DATE).Enabled = True
         cboAuditName.Enabled = True
         txtAuditPos.Locked = False
         mskDate(CA_AUDIT_DATE).Enabled = True
         cmdDate(CA_AUDIT_DATE).Enabled = True
         cboApproveName.Enabled = True
         txtApprovePos.Locked = False
         mskDate(CA_APPROVE_DATE).Enabled = True
         cmdDate(CA_APPROVE_DATE).Enabled = True
         
         txtRemark1.Locked = False
         txtRemark2.Locked = False
         txtRemark3.Locked = False
         txtRemark4.Locked = False
         txtRemark5.Locked = False
         For i = 0 To cmdRemark.count - 1
            cmdRemark(i).Enabled = True
         Next i

         cboCommittee1Name.Enabled = True
         txtCommittee1Pos.Locked = False
         cboCommittee1Res.Enabled = True
         Select Case cboCommittee1Res.listindex
            Case CBO_COMMITTEE1_RES_A
               cboCommittee2Name.Enabled = True
               txtCommittee2Pos.Locked = False
               cboCommittee2Res.Enabled = True
               cboCommittee2Res.listindex = CBO_COMMITTEE2_RES_B
               cboCommittee3Name.Enabled = True
               txtCommittee3Pos.Locked = False
               cboCommittee3Res.Enabled = True
               cboCommittee3Res.listindex = CBO_COMMITTEE3_RES_B
            Case CBO_COMMITTEE1_RES_C
               cboCommittee2Name.Enabled = False
               cboCommittee2Name.Text = ""
               txtCommittee2Pos.Locked = True
               txtCommittee2Pos.Text = ""
               cboCommittee2Res.Enabled = False
               cboCommittee2Res.listindex = -1
               cboCommittee3Name.Enabled = False
               cboCommittee3Name.Text = ""
               txtCommittee3Pos.Locked = True
               txtCommittee3Pos.Text = ""
               cboCommittee3Res.Enabled = False
               cboCommittee3Res.listindex = -1
         End Select
         
         cboCommittee1G1Name.Enabled = True
         txtCommittee1G1Pos.Locked = False
         cboCommittee2G1Name.Enabled = True
         txtCommittee2G1Pos.Locked = False
         cboCommittee3G1Name.Enabled = True
         txtCommittee3G1Pos.Locked = False
         
         grdData.Enabled = True
         If mcArray.ItemCount <> 0 Then
            txtQuotationPrice.Locked = False
            cmdEditDetail.Enabled = True
         Else
            txtQuotationPrice.Locked = True
            cmdEditDetail.Enabled = False
         End If
         
         cmdPrintAttachment.Visible = False
         cmdRequestReserve.Visible = False
         cmdCancelRequestReserve.Visible = False
         cmdSearchF102.Visible = True
         cmdSearchF102.Enabled = True
      
      ' EDIT
      Case Edit
         Select Case mReqStatus
            Case REQ_STATUS_REQUEST '--แก้ทั้งหมด
               lblF101No.ForeColor = CONST_TEXT_RED
               lblDate(CA_F101_DATE).ForeColor = CONST_TEXT_BLUE
               lblInform.ForeColor = CONST_TEXT_BLUE
               lblSubject.ForeColor = CONST_TEXT_BLUE
               lblVatType.ForeColor = CONST_TEXT_BLUE
               lblReason.ForeColor = CONST_TEXT_BLUE
               fraReqType.ForeColor = CONST_TEXT_BLUE
               lblProcureMethod.ForeColor = CONST_TEXT_BLUE
               lblExpectPrice.ForeColor = CONST_TEXT_BLUE
               lblExpectDate.ForeColor = CONST_TEXT_BLUE
               lblCommittee1Seq.ForeColor = CONST_TEXT_BLUE
               lblCommittee1Pos.ForeColor = CONST_TEXT_BLUE
               lblCommittee1Res.ForeColor = CONST_TEXT_BLUE
               Select Case cboCommittee1Res.listindex
                  Case CBO_COMMITTEE1_RES_A
                     lblCommittee2Seq.ForeColor = CONST_TEXT_BLUE
                     lblCommittee2Pos.ForeColor = CONST_TEXT_BLUE
                     lblCommittee2Res.ForeColor = CONST_TEXT_BLUE
                     lblCommittee3Seq.ForeColor = CONST_TEXT_BLUE
                     lblCommittee3Pos.ForeColor = CONST_TEXT_BLUE
                     lblCommittee3Res.ForeColor = CONST_TEXT_BLUE
                  Case CBO_COMMITTEE1_RES_C
                     lblCommittee2Seq.ForeColor = CONST_TEXT_BLACK
                     lblCommittee2Pos.ForeColor = CONST_TEXT_BLACK
                     lblCommittee2Res.ForeColor = CONST_TEXT_BLACK
                     lblCommittee3Seq.ForeColor = CONST_TEXT_BLACK
                     lblCommittee3Pos.ForeColor = CONST_TEXT_BLACK
                     lblCommittee3Res.ForeColor = CONST_TEXT_BLACK
               End Select
               If mcArray.ItemCount <> 0 Then
                  lblQuotationPrice.ForeColor = CONST_TEXT_BLUE
               Else
                  lblQuotationPrice.ForeColor = CONST_TEXT_BLACK
               End If
               
               txtF101No.Locked = False
               cmdF101No.Enabled = False
               mskDate(CA_F101_DATE).Enabled = True
               cmdDate(CA_F101_DATE).Enabled = True
               txtInform.Locked = False
               txtSubject.Locked = False
               cboVatType.Enabled = True
               txtVatRate.Locked = IIf(cboVatType.listindex = CBO_VAT_TYPE_NO_VAT, True, False)
               txtReason.Locked = False
               cboModule.Enabled = True

               cboReqType.Enabled = False
               cboProcureMethod.Enabled = True
               txtProcureReason.Locked = False
               txtExpectPrice.Locked = False
               txtExpectDate.Locked = False
               cboExpectDateType.Enabled = True
               
               Call SetChkReqBGStep_VisibleEnable(True)
               
               cboProposeName.Enabled = True
               txtProposePos.Locked = False
               mskDate(CA_PROPOSE_DATE).Enabled = True
               cmdDate(CA_PROPOSE_DATE).Enabled = True
               cboControlBudgetName.Enabled = True
               txtControlBudgetPos.Locked = False
               mskDate(CA_CONTROL_BUDGET_DATE).Enabled = True
               cmdDate(CA_CONTROL_BUDGET_DATE).Enabled = True
               cboAuditName.Enabled = True
               txtAuditPos.Locked = False
               mskDate(CA_AUDIT_DATE).Enabled = True
               cmdDate(CA_AUDIT_DATE).Enabled = True
               cboApproveName.Enabled = True
               txtApprovePos.Locked = False
               mskDate(CA_APPROVE_DATE).Enabled = True
               cmdDate(CA_APPROVE_DATE).Enabled = True
               
               txtRemark1.Locked = False
               txtRemark2.Locked = False
               txtRemark3.Locked = False
               txtRemark4.Locked = False
               txtRemark5.Locked = False
               For i = 0 To cmdRemark.count - 1
                  cmdRemark(i).Enabled = True
               Next i

               cboCommittee1Name.Enabled = True
               txtCommittee1Pos.Locked = False
               cboCommittee1Res.Enabled = True
               Select Case cboCommittee1Res.listindex
                  Case CBO_COMMITTEE1_RES_A
                     cboCommittee2Name.Enabled = True
                     txtCommittee2Pos.Locked = False
                     cboCommittee2Res.Enabled = True
                     cboCommittee2Res.listindex = CBO_COMMITTEE2_RES_B
                     cboCommittee3Name.Enabled = True
                     txtCommittee3Pos.Locked = False
                     cboCommittee3Res.Enabled = True
                     cboCommittee3Res.listindex = CBO_COMMITTEE3_RES_B
                  Case CBO_COMMITTEE1_RES_C
                     cboCommittee2Name.Enabled = False
                     cboCommittee2Name.Text = ""
                     txtCommittee2Pos.Locked = True
                     txtCommittee2Pos.Text = ""
                     cboCommittee2Res.Enabled = False
                     cboCommittee2Res.listindex = -1
                     cboCommittee3Name.Enabled = False
                     cboCommittee3Name.Text = ""
                     txtCommittee3Pos.Locked = True
                     txtCommittee3Pos.Text = ""
                     cboCommittee3Res.Enabled = False
                     cboCommittee3Res.listindex = -1
               End Select
               
               cboCommittee1G1Name.Enabled = True
               txtCommittee1G1Pos.Locked = False
               cboCommittee2G1Name.Enabled = True
               txtCommittee2G1Pos.Locked = False
               cboCommittee3G1Name.Enabled = True
               txtCommittee3G1Pos.Locked = False
               
               grdData.Enabled = True
               If mcArray.ItemCount <> 0 Then
                  txtQuotationPrice.Locked = False
                  cmdEditDetail.Enabled = True
               Else
                  txtQuotationPrice.Locked = True
                  cmdEditDetail.Enabled = False
               End If
               
               cmdPrintAttachment.Visible = False
               cmdRequestReserve.Visible = False
               cmdCancelRequestReserve.Visible = False
               
            Case REQ_STATUS_REQUEST_RESERVE, REQ_STATUS_RESERVED '--แก้เฉพาะผู้ลงนาม
               lblF101No.ForeColor = CONST_TEXT_RED
               lblDate(CA_F101_DATE).ForeColor = CONST_TEXT_BLACK
               lblInform.ForeColor = CONST_TEXT_BLACK
               lblSubject.ForeColor = CONST_TEXT_BLACK
               lblVatType.ForeColor = CONST_TEXT_BLACK
               lblReason.ForeColor = CONST_TEXT_BLACK
               fraReqType.ForeColor = CONST_TEXT_BLACK
               lblProcureMethod.ForeColor = CONST_TEXT_BLACK
               lblExpectPrice.ForeColor = CONST_TEXT_BLACK
               lblExpectDate.ForeColor = CONST_TEXT_BLACK
               
               lblCommittee1Seq.ForeColor = CONST_TEXT_BLUE
               lblCommittee1Pos.ForeColor = CONST_TEXT_BLUE
               lblCommittee1Res.ForeColor = CONST_TEXT_BLUE
               Select Case cboCommittee1Res.listindex
                  Case CBO_COMMITTEE1_RES_A
                     lblCommittee2Seq.ForeColor = CONST_TEXT_BLUE
                     lblCommittee2Pos.ForeColor = CONST_TEXT_BLUE
                     lblCommittee2Res.ForeColor = CONST_TEXT_BLUE
                     lblCommittee3Seq.ForeColor = CONST_TEXT_BLUE
                     lblCommittee3Pos.ForeColor = CONST_TEXT_BLUE
                     lblCommittee3Res.ForeColor = CONST_TEXT_BLUE
                  Case CBO_COMMITTEE1_RES_C
                     lblCommittee2Seq.ForeColor = CONST_TEXT_BLACK
                     lblCommittee2Pos.ForeColor = CONST_TEXT_BLACK
                     lblCommittee2Res.ForeColor = CONST_TEXT_BLACK
                     lblCommittee3Seq.ForeColor = CONST_TEXT_BLACK
                     lblCommittee3Pos.ForeColor = CONST_TEXT_BLACK
                     lblCommittee3Res.ForeColor = CONST_TEXT_BLACK
               End Select
               If mcArray.ItemCount <> 0 Then
                  lblQuotationPrice.ForeColor = CONST_TEXT_BLUE
               Else
                  lblQuotationPrice.ForeColor = CONST_TEXT_BLACK
               End If
               
               'TAB1
               txtF101No.Locked = True
               cmdF101No.Enabled = False
               mskDate(CA_F101_DATE).Enabled = False
               cmdDate(CA_F101_DATE).Enabled = False
               txtInform.Locked = True
               txtSubject.Locked = True
               cboVatType.Enabled = False
               txtVatRate.Locked = True
               txtReason.Locked = True
               cboModule.Enabled = IIf(cboModule.listindex = -1, True, False)

               cboReqType.Enabled = False
               cboProcureMethod.Enabled = False
               txtProcureReason.Locked = True
               txtExpectPrice.Locked = True
               txtExpectDate.Locked = True
               cboExpectDateType.Enabled = False
               
               Call SetChkReqBGStep_VisibleEnable(False)
               
               'TAB2
               cboProposeName.Enabled = True
               txtProposePos.Locked = False
               mskDate(CA_PROPOSE_DATE).Enabled = True
               cmdDate(CA_PROPOSE_DATE).Enabled = True
               cboControlBudgetName.Enabled = True
               txtControlBudgetPos.Locked = False
               mskDate(CA_CONTROL_BUDGET_DATE).Enabled = True
               cmdDate(CA_CONTROL_BUDGET_DATE).Enabled = True
               cboAuditName.Enabled = True
               txtAuditPos.Locked = False
               mskDate(CA_AUDIT_DATE).Enabled = True
               cmdDate(CA_AUDIT_DATE).Enabled = True
               cboApproveName.Enabled = True
               txtApprovePos.Locked = False
               mskDate(CA_APPROVE_DATE).Enabled = True
               cmdDate(CA_APPROVE_DATE).Enabled = True
               
               'TAB3
               txtRemark1.Locked = False
               txtRemark2.Locked = False
               txtRemark3.Locked = False
               txtRemark4.Locked = False
               txtRemark5.Locked = False
               For i = 0 To cmdRemark.count - 1
                  cmdRemark(i).Enabled = True
               Next i
               
               'TAB4
               cboCommittee1Name.Enabled = True
               txtCommittee1Pos.Locked = False
               cboCommittee1Res.Enabled = True
               Select Case cboCommittee1Res.listindex
                  Case CBO_COMMITTEE1_RES_A
                     cboCommittee2Name.Enabled = True
                     txtCommittee2Pos.Locked = False
                     cboCommittee2Res.Enabled = True
                     cboCommittee2Res.listindex = CBO_COMMITTEE2_RES_B
                     cboCommittee3Name.Enabled = True
                     txtCommittee3Pos.Locked = False
                     cboCommittee3Res.Enabled = True
                     cboCommittee3Res.listindex = CBO_COMMITTEE3_RES_B
                  Case CBO_COMMITTEE1_RES_C
                     cboCommittee2Name.Enabled = False
                     cboCommittee2Name.Text = ""
                     txtCommittee2Pos.Locked = True
                     txtCommittee2Pos.Text = ""
                     cboCommittee2Res.Enabled = False
                     cboCommittee2Res.listindex = -1
                     cboCommittee3Name.Enabled = False
                     cboCommittee3Name.Text = ""
                     txtCommittee3Pos.Locked = True
                     txtCommittee3Pos.Text = ""
                     cboCommittee3Res.Enabled = False
                     cboCommittee3Res.listindex = -1
               End Select
               
               'TAB5
               cboCommittee1G1Name.Enabled = True
               txtCommittee1G1Pos.Locked = False
               cboCommittee2G1Name.Enabled = True
               txtCommittee2G1Pos.Locked = False
               cboCommittee3G1Name.Enabled = True
               txtCommittee3G1Pos.Locked = False
               
               grdData.Enabled = False
               txtQuotationPrice.Locked = True
               cmdEditDetail.Enabled = False
               
               cmdPrintAttachment.Visible = False
               cmdRequestReserve.Visible = False
               cmdCancelRequestReserve.Visible = False
            
         End Select
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function EncodeVatType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_VAT_TYPE_INCLUDE_VAT
         EncodeVatType = VAT_TYPE_INCLUDE_VAT
      Case CBO_VAT_TYPE_EXCLUDE_VAT
         EncodeVatType = VAT_TYPE_EXCLUDE_VAT
      Case CBO_VAT_TYPE_NO_VAT
         EncodeVatType = VAT_TYPE_NO_VAT
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeVatType")
   Err.Raise gErrhandler.LastErrNo, "EncodeVatType", gErrhandler.LastErrMsg
End Function

Private Function EncodeReqType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_F101_REQ_TYPE_REC_PAY
         EncodeReqType = F101_REQ_TYPE_REC_PAY
      Case CBO_F101_REQ_TYPE_STOCK
         EncodeReqType = F101_REQ_TYPE_STOCK
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeReqType")
   Err.Raise gErrhandler.LastErrNo, "EncodeReqType", gErrhandler.LastErrMsg
End Function

Private Function EncodeProcureMethod(Index As Integer) As String
On Error GoTo ErrHandle
   If mCArrayProcureMethod.ItemCount > 0 Then
      EncodeProcureMethod = mCArrayProcureMethod((Index + 1), COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "EncodeProcureMethod", gErrhandler.LastErrMsg
End Function

'Private Function EncodeProcureMethod(pProcureCode As String) As String
'On Error GoTo ErrHandle
'
'   Select Case pProcureCode
'      Case PROCURE_METHOD_DEAL_DESC
'         EncodeProcureMethod = PROCURE_METHOD_DEAL
'      Case PROCURE_METHOD_QUATATION_DESC
'         EncodeProcureMethod = PROCURE_METHOD_QUATATION
'   End Select
'
'BEFORE_EXIT:
'   Exit Function
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "EncodeProcureMethod")
'   Err.Raise gErrhandler.LastErrNo, "EncodeProcureMethod", gErrhandler.LastErrMsg
'End Function

Private Function EncodeExpectDateType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_EXPECT_DATE_TYPE_W
         EncodeExpectDateType = EXPECT_DATE_TYPE_W
      Case CBO_EXPECT_DATE_TYPE_N
         EncodeExpectDateType = EXPECT_DATE_TYPE_N
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeExpectDateType")
   Err.Raise gErrhandler.LastErrNo, "EncodeExpectDateType", gErrhandler.LastErrMsg
End Function

Private Function EncodeCommittee1Res(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_COMMITTEE1_RES_A
         EncodeCommittee1Res = COMMITTEE_RES_A
      Case CBO_COMMITTEE1_RES_C
         EncodeCommittee1Res = COMMITTEE_RES_C
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeCommittee1Res")
   Err.Raise gErrhandler.LastErrNo, "EncodeCommittee1Res", gErrhandler.LastErrMsg
End Function

Private Function EncodeCommittee2Res(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_COMMITTEE2_RES_B
         EncodeCommittee2Res = COMMITTEE_RES_B
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeCommittee2Res")
   Err.Raise gErrhandler.LastErrNo, "EncodeCommittee2Res", gErrhandler.LastErrMsg
End Function

Private Function EncodeCommittee3Res(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_COMMITTEE3_RES_B
         EncodeCommittee3Res = COMMITTEE_RES_B
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeCommittee3Res")
   Err.Raise gErrhandler.LastErrNo, "EncodeCommittee3Res", gErrhandler.LastErrMsg
End Function

Private Function EncodeFlagRequest(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_F101_REQ_TYPE_REC_PAY
         EncodeFlagRequest = FLAG_REQUEST_FOR_PAY
      Case CBO_F101_REQ_TYPE_STOCK
         EncodeFlagRequest = FLAG_REQUEST_FOR_STOCK
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeFlagRequest")
   Err.Raise gErrhandler.LastErrNo, "EncodeFlagRequest", gErrhandler.LastErrMsg
End Function

Private Function EncodeModulePrice(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case CBO_MODULE_PRICE
         EncodeModulePrice = MODULE_PRICE
      Case CBO_MODULE_PRICE_QUALITY
         EncodeModulePrice = MODULE_PRICE_QUALITY
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeModulePrice")
   Err.Raise gErrhandler.LastErrNo, "EncodeModulePrice", gErrhandler.LastErrMsg
End Function

Private Function DecodeVatType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case VAT_TYPE_INCLUDE_VAT
         DecodeVatType = CBO_VAT_TYPE_INCLUDE_VAT
      Case VAT_TYPE_EXCLUDE_VAT
         DecodeVatType = CBO_VAT_TYPE_EXCLUDE_VAT
      Case VAT_TYPE_NO_VAT
         DecodeVatType = CBO_VAT_TYPE_NO_VAT
      Case Else
         DecodeVatType = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeVatType")
   Err.Raise gErrhandler.LastErrNo, "DecodeVatType", gErrhandler.LastErrMsg
End Function

Private Function DecodeReqType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case F101_REQ_TYPE_REC_PAY
         DecodeReqType = CBO_F101_REQ_TYPE_REC_PAY
      Case F101_REQ_TYPE_STOCK
         DecodeReqType = CBO_F101_REQ_TYPE_STOCK
      Case Else
         DecodeReqType = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReqType")
   Err.Raise gErrhandler.LastErrNo, "DecodeReqType", gErrhandler.LastErrMsg
End Function

Private Function DecodeProcureMethod(value As String) As Integer
On Error GoTo ErrHandle

   If mCArrayProcureMethod.ItemCount > 0 Then
      DecodeProcureMethod = mCArrayProcureMethod.FindItem(COL_CBO_PROCURE_METHOD.C_PROCURE_METHOD, value) - 1
   End If

'   Select Case value
'      Case PROCURE_METHOD_DEAL
'         DecodeProcureMethod = CBO_PROCURE_METHOD_DEAL
'      Case PROCURE_METHOD_QUATATION
'         DecodeProcureMethod = CBO_PROCURE_METHOD_QUATATION
'      Case Else
'         DecodeProcureMethod = -1
'   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "DecodeProcureMethod", gErrhandler.LastErrMsg
End Function

Private Function DecodeExpectDateType(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case EXPECT_DATE_TYPE_W
         DecodeExpectDateType = CBO_EXPECT_DATE_TYPE_W
      Case EXPECT_DATE_TYPE_N
         DecodeExpectDateType = CBO_EXPECT_DATE_TYPE_N
      Case Else
         DecodeExpectDateType = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeExpectDateType")
   Err.Raise gErrhandler.LastErrNo, "DecodeExpectDateType", gErrhandler.LastErrMsg
End Function

Private Function DecodeCommittee1Res(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case COMMITTEE_RES_A
         DecodeCommittee1Res = CBO_COMMITTEE1_RES_A
      Case COMMITTEE_RES_C
         DecodeCommittee1Res = CBO_COMMITTEE1_RES_C
      Case Else
         DecodeCommittee1Res = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCommittee1Res")
   Err.Raise gErrhandler.LastErrNo, "DecodeCommittee1Res", gErrhandler.LastErrMsg
End Function

Private Function DecodeCommittee2Res(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case COMMITTEE_RES_B
         DecodeCommittee2Res = CBO_COMMITTEE2_RES_B
      Case Else
         DecodeCommittee2Res = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCommittee2Res")
   Err.Raise gErrhandler.LastErrNo, "DecodeCommittee2Res", gErrhandler.LastErrMsg
End Function

Private Function DecodeCommittee3Res(value As String) As Integer
On Error GoTo ErrHandle
   
   Select Case value
      Case COMMITTEE_RES_B
         DecodeCommittee3Res = CBO_COMMITTEE3_RES_B
      Case Else
         DecodeCommittee3Res = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCommittee3Res")
   Err.Raise gErrhandler.LastErrNo, "DecodeCommittee3Res", gErrhandler.LastErrMsg
End Function

Private Function DecodeReqStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case REQ_STATUS_OPEN
         DecodeReqStatus = REQ_STATUS_OPEN_DESC
      Case REQ_STATUS_REQUEST
         DecodeReqStatus = REQ_STATUS_REQUEST_DESC
      Case REQ_STATUS_QUOTATION
         DecodeReqStatus = REQ_STATUS_QUATATION_DESC
      Case REQ_STATUS_REQUEST_RESERVE
         DecodeReqStatus = REQ_STATUS_REQUEST_RESERVE_DESC
      Case REQ_STATUS_RESERVED
         DecodeReqStatus = REQ_STATUS_RESERVED_DESC
      Case REQ_STATUS_APPROVE
         DecodeReqStatus = REQ_STATUS_APPROVE_DESC
      Case REQ_STATUS_CLOSE
         DecodeReqStatus = REQ_STATUS_CLOSE_DESC
      Case REQ_STATUS_REQUEST_SPEND
         DecodeReqStatus = REQ_STATUS_REQUEST_SPEND_DESC
      Case REQ_STATUS_SPENT
         DecodeReqStatus = REQ_STATUS_SPENT_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReqStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeReqStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeModulePrice(value As String) As Integer
On Error GoTo ErrHandle

   Select Case value
      Case MODULE_PRICE
         DecodeModulePrice = CBO_MODULE_PRICE
      Case MODULE_PRICE_QUALITY
         DecodeModulePrice = CBO_MODULE_PRICE_QUALITY
      Case Else
         DecodeModulePrice = -1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeModulePrice")
   Err.Raise gErrhandler.LastErrNo, "DecodeModulePrice", gErrhandler.LastErrMsg
End Function

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim clsValidate As clsValidateCboOfficer
   
   ValidateMainData = False
   
   If Not AccValidate_Lengh(txtF101No.Text, lblF101No.Caption, 1, 20, True, True) Then
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_F101_DATE).Text, "วันที่ใบขอซื้อขอจ้าง", True, True) Then
      mLock.UnlockUI
      If mskDate(CA_F101_DATE).Enabled And mskDate(CA_F101_DATE).Visible Then
         mskDate(CA_F101_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtInform.Text, lblInform.Caption, 1, 50, True, True) Then
      mLock.UnlockUI
      If txtInform.Enabled And txtInform.Visible Then
         txtInform.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSubject.Text, lblSubject.Caption, 1, 50, True, True) Then
      mLock.UnlockUI
      If txtSubject.Enabled And txtSubject.Visible Then
         txtSubject.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboVatType.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, lblVatType, Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboVatType.Enabled And cboVatType.Visible Then
         cboVatType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboVatType.listindex
      Case CBO_VAT_TYPE_INCLUDE_VAT, CBO_VAT_TYPE_EXCLUDE_VAT
         If Not AccValidate_Number(txtVatRate.Text, "อัตราภาษี", True, False) Then
            mLock.UnlockUI
            If txtVatRate.Enabled And txtVatRate.Visible Then
               txtVatRate.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End Select
   
   If Not AccValidate_Lengh(txtReason.Text, lblReason.Caption, 1, 250, True, True) Then
      mLock.UnlockUI
      If txtReason.Enabled And txtReason.Visible Then
         txtReason.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' TAB จัดซื้อ/จัดจ้าง
   If cboReqType.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, lblReqType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If cboReqType.Enabled And cboReqType.Visible Then
         cboReqType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mcArray.ItemCount = 0 Then
      MsgBox GetMsg(Reguire_OptionButton, "ใบเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdSearchF102.Enabled And cmdSearchF102.Visible Then
         cmdSearchF102.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboProcureMethod.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, lblProcureMethod.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If cboProcureMethod.Enabled And cboProcureMethod.Visible Then
         cboProcureMethod.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If cboModule.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, Label2.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If cboModule.Enabled And cboModule.Visible Then
         cboModule.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(txtProcureReason.Text, lblProcureReason.Caption, 1, 80, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If txtProcureReason.Enabled And txtProcureReason.Visible Then
         txtProcureReason.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtExpectPrice.Text, lblExpectPrice.Caption, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If txtExpectPrice.Enabled And txtExpectPrice.Visible Then
         txtExpectPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtExpectDate.Text, "จำนวนวันที่กำหนดให้แล้วเสร็จ", True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If txtExpectDate.Enabled And txtExpectDate.Visible Then
         txtExpectDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboExpectDateType.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, "ประเภทวันที่กำหนดให้แล้วเสร็จ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_MAIN)
      If cboExpectDateType.Enabled And cboExpectDateType.Visible Then
         cboExpectDateType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   ' TAB ผู้ลงนาม
   If Not AccValidate_Lengh(cboProposeName.Text, "ชื่อ" & lblProposeName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboProposeName.Enabled And cboProposeName.Visible Then
         cboProposeName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtProposePos.Text, "ตำแหน่ง" & lblProposeName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtProposePos.Enabled And txtProposePos.Visible Then
         txtProposePos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_PROPOSE_DATE).Text, "วันที่ขออนุมัติ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_PROPOSE_DATE).Enabled And mskDate(CA_PROPOSE_DATE).Visible Then
         mskDate(CA_PROPOSE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_PROPOSE_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_PROPOSE_DATE).Text, mskDate(CA_F101_DATE).Text, "วันที่ขออนุมัติ", "วันที่ใบขอซื้อขอจ้าง", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_PROPOSE_DATE).Enabled And mskDate(CA_PROPOSE_DATE).Visible Then
            mskDate(CA_PROPOSE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(cboControlBudgetName.Text, "ชื่อ" & lblControlBudgetName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboControlBudgetName.Enabled And cboControlBudgetName.Visible Then
         cboControlBudgetName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtControlBudgetPos.Text, "ตำแหน่ง" & lblControlBudgetName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtControlBudgetPos.Enabled And txtControlBudgetPos.Visible Then
         txtControlBudgetPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_CONTROL_BUDGET_DATE).Text, "วันที่ควบคุมงบประมาณ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_CONTROL_BUDGET_DATE).Enabled And mskDate(CA_CONTROL_BUDGET_DATE).Visible Then
         mskDate(CA_CONTROL_BUDGET_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_CONTROL_BUDGET_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_CONTROL_BUDGET_DATE).Text, mskDate(CA_F101_DATE).Text, "วันที่ควบคุมงบประมาณ", "วันที่ใบขอซื้อขอจ้าง", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_CONTROL_BUDGET_DATE).Enabled And mskDate(CA_CONTROL_BUDGET_DATE).Visible Then
            mskDate(CA_CONTROL_BUDGET_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(cboAuditName.Text, "ชื่อ" & lblAuditName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboAuditName.Enabled And cboAuditName.Visible Then
         cboAuditName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtAuditPos.Text, "ตำแหน่ง" & lblAuditName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtAuditPos.Enabled And txtAuditPos.Visible Then
         txtAuditPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_AUDIT_DATE).Text, "วันที่ตรวจสอบ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_AUDIT_DATE).Enabled And mskDate(CA_AUDIT_DATE).Visible Then
         mskDate(CA_AUDIT_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_AUDIT_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_AUDIT_DATE).Text, mskDate(CA_F101_DATE).Text, "วันที่ตรวจสอบ", "วันที่ใบขอซื้อขอจ้าง", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_AUDIT_DATE).Enabled And mskDate(CA_AUDIT_DATE).Visible Then
            mskDate(CA_AUDIT_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(cboApproveName.Text, "ชื่อ" & lblApproveName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If cboApproveName.Enabled And cboApproveName.Visible Then
         cboApproveName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtApprovePos.Text, "ตำแหน่ง" & lblApproveName.Caption, 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If txtApprovePos.Enabled And txtApprovePos.Visible Then
         txtApprovePos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_APPROVE_DATE).Text, "วันที่อนุมัติ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_SIGN)
      If mskDate(CA_APPROVE_DATE).Enabled And mskDate(CA_APPROVE_DATE).Visible Then
         mskDate(CA_APPROVE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_APPROVE_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_APPROVE_DATE).Text, mskDate(CA_F101_DATE).Text, "วันที่อนุมัติ", "วันที่ใบขอซื้อขอจ้าง", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_SIGN)
         If mskDate(CA_APPROVE_DATE).Enabled And mskDate(CA_APPROVE_DATE).Visible Then
            mskDate(CA_APPROVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateDuplicateName(CA_TAB_SIGN) Then
      GoTo BEFORE_EXIT
   End If
   
   ' TAB หมายเหตุ
   If Not AccValidate_Lengh(txtRemark1.Text, "หมายเหตุบรรทัดที่ 1", 1, txtRemark1.MaxLength, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark1.Enabled And txtRemark1.Visible Then
         txtRemark1.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark2.Text, "หมายเหตุบรรทัดที่ 2", 1, txtRemark2.MaxLength, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark2.Enabled And txtRemark2.Visible Then
         txtRemark2.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark3.Text, "หมายเหตุบรรทัดที่ 3", 1, txtRemark3.MaxLength, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark3.Enabled And txtRemark3.Visible Then
         txtRemark3.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark4.Text, "หมายเหตุบรรทัดที่ 4", 1, txtRemark4.MaxLength, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark4.Enabled And txtRemark4.Visible Then
         txtRemark4.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark5.Text, "หมายเหตุบรรทัดที่ 5", 1, txtRemark5.MaxLength, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_REMARK)
      If txtRemark5.Enabled And txtRemark5.Visible Then
         txtRemark5.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' TAB คณะกรรมการตรวจรับ
   If Not AccValidate_Lengh(cboCommittee1Name.Text, "ชื่อกรรมการตรวจรับคนที่ 1", 1, 100, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE)
      If cboCommittee1Name.Enabled And cboCommittee1Name.Visible Then
         cboCommittee1Name.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtCommittee1Pos.Text, "ตำแหน่งกรรมการตรวจรับคนที่ 1", 1, 100, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE)
         If txtCommittee1Pos.Enabled And txtCommittee1Pos.Visible Then
            txtCommittee1Pos.SetFocus
         End If
      GoTo BEFORE_EXIT
   End If
   
   If cboCommittee1Res.listindex = -1 Then
      MsgBox GetMsg(Require_Data_Combo, "ความรับผิดชอบกรรมการตรวจรับคนที่ 1"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE)
      If cboCommittee1Res.Enabled And cboCommittee1Res.Visible Then
         cboCommittee1Res.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboCommittee1Res.listindex
      Case CBO_COMMITTEE1_RES_A
         If Not AccValidate_Lengh(cboCommittee2Name.Text, "ชื่อกรรมการตรวจรับคนที่ 2", 1, 100, True, True) Then
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If cboCommittee2Name.Enabled And cboCommittee2Name.Visible Then
               cboCommittee2Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtCommittee2Pos.Text, "ตำแหน่งกรรมการตรวจรับคนที่ 2", 1, 100, True, True) Then
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If txtCommittee2Pos.Enabled And txtCommittee2Pos.Visible Then
               txtCommittee2Pos.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboCommittee2Res.listindex = -1 Then
            MsgBox GetMsg(Require_Data_Combo, "ความรับผิดชอบกรรมการตรวจรับคนที่ 2"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If cboCommittee2Res.Enabled And cboCommittee2Res.Visible Then
               cboCommittee2Res.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(cboCommittee3Name.Text, "ชื่อกรรมการตรวจรับคนที่ 3", 1, 100, True, True) Then
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If cboCommittee3Name.Enabled And cboCommittee3Name.Visible Then
               cboCommittee3Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtCommittee3Pos.Text, "ตำแหน่งกรรมการตรวจรับคนที่ 3", 1, 100, True, True) Then
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If txtCommittee3Pos.Enabled And txtCommittee3Pos.Visible Then
               txtCommittee3Pos.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboCommittee3Res.listindex = -1 Then
            MsgBox GetMsg(Require_Data_Combo, "ความรับผิดชอบกรรมการตรวจรับคนที่ 3"), vbExclamation, MSG_TITLE_EXCLAMATION
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If cboCommittee3Res.Enabled And cboCommittee3Res.Visible Then
               cboCommittee3Res.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case CBO_COMMITTEE1_RES_C
         ' Do Nothing
   End Select
   
   If Not ValidateDuplicateName(CA_TAB_COMMITTEE) Then
      GoTo BEFORE_EXIT
   End If
   
   ' TAB คณะกรรมการประเมินราคากลาง
   If Not AccValidate_Lengh(cboCommittee1G1Name.Text, "ชื่อกรรมการประเมินราคากลางคนที่ 1", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE_G1)
      If cboCommittee1G1Name.Enabled And cboCommittee1G1Name.Visible Then
         cboCommittee1G1Name.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtCommittee1G1Pos.Text, "ตำแหน่งกรรมการประเมินราคากลางคนที่ 1", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE_G1)
      If txtCommittee1G1Pos.Enabled And txtCommittee1G1Pos.Visible Then
         txtCommittee1G1Pos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboCommittee2G1Name.Text, "ชื่อกรรมการประเมินราคากลางคนที่ 2", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE_G1)
      If cboCommittee2G1Name.Enabled And cboCommittee2G1Name.Visible Then
         cboCommittee2G1Name.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtCommittee2G1Pos.Text, "ตำแหน่งกรรมการประเมินราคากลางคนที่ 2", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE_G1)
      If txtCommittee2G1Pos.Enabled And txtCommittee2G1Pos.Visible Then
         txtCommittee2G1Pos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboCommittee3G1Name.Text, "ชื่อกรรมการประเมินราคากลางคนที่ 3", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE_G1)
      If cboCommittee3G1Name.Enabled And cboCommittee3G1Name.Visible Then
         cboCommittee3G1Name.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtCommittee3G1Pos.Text, "ตำแหน่งกรรมการประเมินราคากลางคนที่ 3", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_COMMITTEE_G1)
      If txtCommittee3G1Pos.Enabled And txtCommittee3G1Pos.Visible Then
         txtCommittee3G1Pos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(cboCommittee1G1Name.Text)) <> 0 Or Len(Trim$(cboCommittee2G1Name.Text)) <> 0 Or Len(Trim$(cboCommittee3G1Name.Text)) <> 0 _
   Or Len(Trim$(txtCommittee1G1Pos.Text)) <> 0 Or Len(Trim$(txtCommittee2G1Pos.Text)) <> 0 Or Len(Trim$(txtCommittee3G1Pos.Text)) <> 0 Then
      If Len(Trim$(cboCommittee1G1Name.Text)) = 0 Or Len(Trim$(cboCommittee2G1Name.Text)) = 0 Or Len(Trim$(cboCommittee3G1Name.Text)) = 0 _
      Or Len(Trim$(txtCommittee1G1Pos.Text)) = 0 Or Len(Trim$(txtCommittee2G1Pos.Text)) = 0 Or Len(Trim$(txtCommittee3G1Pos.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "คณะกรรมการประเมินราคากลางให้ครบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_COMMITTEE_G1)
         If Len(Trim$(cboCommittee1G1Name.Text)) = 0 Then
            If cboCommittee1G1Name.Enabled And cboCommittee1G1Name.Visible Then
               cboCommittee1G1Name.SetFocus
            End If
         ElseIf Len(Trim$(txtCommittee1G1Pos.Text)) = 0 Then
            If txtCommittee1G1Pos.Enabled And txtCommittee1G1Pos.Visible Then
               txtCommittee1G1Pos.SetFocus
            End If
         ElseIf Len(Trim$(cboCommittee2G1Name.Text)) = 0 Then
            If cboCommittee2G1Name.Enabled And cboCommittee2G1Name.Visible Then
               cboCommittee2G1Name.SetFocus
            End If
         ElseIf Len(Trim$(txtCommittee2G1Pos.Text)) = 0 Then
            If txtCommittee2G1Pos.Enabled And txtCommittee2G1Pos.Visible Then
               txtCommittee2G1Pos.SetFocus
            End If
         ElseIf Len(Trim$(cboCommittee3G1Name.Text)) = 0 Then
            If cboCommittee3G1Name.Enabled And cboCommittee3G1Name.Visible Then
               cboCommittee3G1Name.SetFocus
            End If
         ElseIf Len(Trim$(txtCommittee3G1Pos.Text)) = 0 Then
            If txtCommittee3G1Pos.Enabled And txtCommittee3G1Pos.Visible Then
               txtCommittee3G1Pos.SetFocus
            End If
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateDuplicateName(CA_TAB_COMMITTEE_G1) Then
      GoTo BEFORE_EXIT
   End If
   
   ' DETAIL ราคาที่สืบทราบ
   For i = 1 To mcArray.ItemCount
      If Len(mcArray(i, GCOL.C_TOTAL_QUOTATION_PRICE)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ราคาที่สืบทราบให้ครบทุกรายการ"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         grdData.row = i
         If txtQuotationPrice.Enabled And txtQuotationPrice.Visible Then
            txtQuotationPrice.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Next i
      
   Set clsValidate = New clsValidateCboOfficer
   clsValidate.GroupName = SmartTab.MenuName(CA_TAB_SIGN)
   Call clsValidate.AddCombo(cboProposeName)
   Call clsValidate.AddCombo(cboControlBudgetName)
   Call clsValidate.AddCombo(cboAuditName)
   Call clsValidate.AddCombo(cboApproveName)
   If Not clsValidate.Validate Then
      Call SetSmartTab(CA_TAB_SIGN)
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   Set clsValidate = New clsValidateCboOfficer
   clsValidate.GroupName = SmartTab.MenuName(CA_TAB_COMMITTEE)
   Call clsValidate.AddCombo(cboCommittee1Name)
   Call clsValidate.AddCombo(cboCommittee2Name)
   Call clsValidate.AddCombo(cboCommittee3Name)
   If Not clsValidate.Validate Then
      Call SetSmartTab(CA_TAB_COMMITTEE)
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   Set clsValidate = New clsValidateCboOfficer
   clsValidate.GroupName = SmartTab.MenuName(CA_TAB_COMMITTEE_G1)
   Call clsValidate.AddCombo(cboCommittee1G1Name)
   Call clsValidate.AddCombo(cboCommittee2G1Name)
   Call clsValidate.AddCombo(cboCommittee3G1Name)
   If Not clsValidate.Validate Then
      Call SetSmartTab(CA_TAB_COMMITTEE_G1)
      GoTo BEFORE_EXIT
   End If
   Set clsValidate = Nothing
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailData() As Boolean
On Error GoTo ErrHandle
   
   ValidateDetailData = False
   
   If Not AccValidate_Date(mskDate(CA_F101_DATE).Text, lblDate(CA_F101_DATE).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(CA_F101_DATE).Enabled And mskDate(CA_F101_DATE).Visible Then
         mskDate(CA_F101_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtQuotationPrice.Text, "ราคาที่สืบทราบ", True, False) Then
      mLock.UnlockUI
      If txtQuotationPrice.Enabled And txtQuotationPrice.Visible Then
         txtQuotationPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   ValidateDetailData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDuplicateName(Index As Integer) As Boolean
On Error GoTo ErrHandle
   
   ValidateDuplicateName = False
   
   Select Case Index
      Case CA_TAB_SIGN
         If Trim$(cboProposeName.Text) = Trim$(cboControlBudgetName.Text) And Len(Trim$(cboControlBudgetName.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อ" & lblControlBudgetName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_SIGN)
            If cboControlBudgetName.Enabled And cboControlBudgetName.Visible Then
               cboControlBudgetName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboProposeName.Text) = Trim$(cboAuditName.Text) And Len(Trim$(cboAuditName.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อ" & lblAuditName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_SIGN)
            If cboAuditName.Enabled And cboAuditName.Visible Then
               cboAuditName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboProposeName.Text) = Trim$(cboApproveName.Text) And Len(Trim$(cboApproveName.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อ" & lblApproveName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_SIGN)
            If cboApproveName.Enabled And cboApproveName.Visible Then
               cboApproveName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboControlBudgetName.Text) = Trim$(cboAuditName.Text) And Len(Trim$(cboAuditName.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อ" & lblAuditName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_SIGN)
            If cboAuditName.Enabled And cboAuditName.Visible Then
               cboAuditName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboControlBudgetName.Text) = Trim$(cboApproveName.Text) And Len(Trim$(cboApproveName.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อ" & lblApproveName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_SIGN)
            If cboApproveName.Enabled And cboApproveName.Visible Then
               cboApproveName.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboAuditName.Text) = Trim$(cboApproveName.Text) And Len(Trim$(cboApproveName.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อ" & lblApproveName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_SIGN)
            If cboApproveName.Enabled And cboApproveName.Visible Then
               cboApproveName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case CA_TAB_COMMITTEE
         If Trim$(cboCommittee1Name.Text) = Trim$(cboCommittee2Name.Text) And Len(Trim$(cboCommittee2Name.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อกรรมการตรวจรับ คนที่ 2 "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If cboCommittee2Name.Enabled And cboCommittee2Name.Visible Then
               cboCommittee2Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboCommittee1Name.Text) = Trim$(cboCommittee3Name.Text) And Len(Trim$(cboCommittee3Name.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อกรรมการตรวจรับ คนที่ 3 "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If cboCommittee3Name.Enabled And cboCommittee3Name.Visible Then
               cboCommittee3Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboCommittee2Name.Text) = Trim$(cboCommittee3Name.Text) And Len(Trim$(cboCommittee3Name.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อกรรมการตรวจรับ คนที่ 3 "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE)
            If cboCommittee3Name.Enabled And cboCommittee3Name.Visible Then
               cboCommittee3Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case CA_TAB_COMMITTEE_G1
         If Trim$(cboCommittee1G1Name.Text) = Trim$(cboCommittee2G1Name.Text) And Len(Trim$(cboCommittee2G1Name.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อกรรมการประเมินราคากลาง คนที่ 2 "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE_G1)
            If cboCommittee2G1Name.Enabled And cboCommittee2G1Name.Visible Then
               cboCommittee2G1Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboCommittee1G1Name.Text) = Trim$(cboCommittee3G1Name.Text) And Len(Trim$(cboCommittee3G1Name.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อกรรมการประเมินราคากลาง คนที่ 3 "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE_G1)
            If cboCommittee3G1Name.Enabled And cboCommittee3G1Name.Visible Then
               cboCommittee3G1Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Trim$(cboCommittee2G1Name.Text) = Trim$(cboCommittee3G1Name.Text) And Len(Trim$(cboCommittee3G1Name.Text)) <> 0 Then
            MsgBox GetMsg(Duplicate_Data, "ชื่อกรรมการประเมินราคากลาง คนที่ 3 "), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call SetSmartTab(CA_TAB_COMMITTEE_G1)
            If cboCommittee3G1Name.Enabled And cboCommittee3G1Name.Visible Then
               cboCommittee3G1Name.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   ValidateDuplicateName = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDuplicateName")
   Err.Raise gErrhandler.LastErrNo, "ValidateDuplicateName", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   LoadData = False
   
   If Not GetF101 Then
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetail
   Call CalculateTotalAmount
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ExecuteData(ByVal pExecuteMode As Enum_ExecuteMode) As Boolean
On Error GoTo ErrHandle
   
   ExecuteData = False
   
   Select Case pExecuteMode
      Case EX_INSERT
          If Not ValidateMainData Then
            GoTo BEFORE_EXIT
         End If
         
         If Not InsertF101 Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_UPDATE
          If Not ValidateMainData Then
            GoTo BEFORE_EXIT
         End If
      
         If Not UpdateF101 Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_DELETE
         If MsgBox(GetMsg(Delete_Data_Confirm, "ใบขอซื้อ / ขอจ้าง"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not DeleteF101 Then
            GoTo BEFORE_EXIT
         End If
         
         Call ClearData
         
         mMainMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
   
      Case EX_CONFIRM
         If MsgBox(GetMsg(Confirmation, "ส่งกันงบฯ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not UpdateF101AccStatus(SVO_UPD_ACC_STATUS_REQ_RESERVE) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_CANCEL_CONFIRM
         If MsgBox(GetMsg(Confirmation, "ยกเลิกส่งกันงบฯ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not UpdateF101AccStatus(SVO_UPD_ACC_STATUS_CANCEL_REQ_RESERVE) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   ExecuteData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExecuteData")
   Err.Raise gErrhandler.LastErrNo, "ExecuteData", gErrhandler.LastErrMsg
End Function

Private Function GetF101() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   Dim dblVatRate As Double
   Dim dblLastPrice As Double
   
   Dim strOrgID As String
   Dim strF101No As String
   
   GetF101 = False
   
   strServiceName = "E10_GetF101"
   
   mcArray.Clear
   mCGridEx.Rebind
   Call ClearSubData

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF101No = txtF101No.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F101_NO", strF101No) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   txtF101No.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   mF101No = txtF101No.Text
   mF101ID = SASDGetValue(gSaSc, lngSout, "F101_ID")
   mskDate(CA_F101_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   txtInform.Text = SASDGetValue(gSaSc, lngSout, "INFORM")
   txtSubject.Text = SASDGetValue(gSaSc, lngSout, "SUBJECT")
   mVAT_TYPE = SASDGetValue(gSaSc, lngSout, "VAT_TYPE")
   cboVatType.listindex = DecodeVatType(mVAT_TYPE)
   txtVatRate.Text = IIf(cboVatType.listindex = CBO_VAT_TYPE_NO_VAT, "", SASDGetValue(gSaSc, lngSout, "VAT_RATE"))
   txtReason.Text = SASDGetValue(gSaSc, lngSout, "REASON")
   cboReqType.listindex = DecodeReqType(SASDGetValue(gSaSc, lngSout, "REQ_TYPE"))
   cboProcureMethod.listindex = DecodeProcureMethod(SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD"))
   mProcureMethodDesc = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD_DESC")
   txtProcureRefNo.Text = SASDGetValue(gSaSc, lngSout, "PROCURE_REF_NO")
   txtProcureReason.Text = SASDGetValue(gSaSc, lngSout, "PROCURE_REASON")
   txtExpectPrice.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "EXPECT_PRICE"))
   txtExpectDate.Text = SASDGetValue(gSaSc, lngSout, "EXPECT_DATE")
   cboExpectDateType.listindex = DecodeExpectDateType(SASDGetValue(gSaSc, lngSout, "EXPECT_DATE_TYPE"))
   
   cboProposeName.Text = SASDGetValue(gSaSc, lngSout, "PROPOSE_NAME")
   txtProposePos.Text = SASDGetValue(gSaSc, lngSout, "PROPOSE_POS")
   mskDate(CA_PROPOSE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "PROPOSE_DATE"), , True)
   cboControlBudgetName.Text = SASDGetValue(gSaSc, lngSout, "CONTROL_BUDGET_NAME")
   txtControlBudgetPos.Text = SASDGetValue(gSaSc, lngSout, "CONTROL_BUDGET_POS")
   mskDate(CA_CONTROL_BUDGET_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CONTROL_BUDGET_DATE"), , True)
   cboAuditName.Text = SASDGetValue(gSaSc, lngSout, "AUDIT_NAME")
   txtAuditPos.Text = SASDGetValue(gSaSc, lngSout, "AUDIT_POS")
   mskDate(CA_AUDIT_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "AUDIT_DATE"), , True)
   cboApproveName.Text = SASDGetValue(gSaSc, lngSout, "APPROVE_NAME")
   txtApprovePos.Text = SASDGetValue(gSaSc, lngSout, "APPROVE_POS")
   mskDate(CA_APPROVE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "APPROVE_DATE"), , True)
   
   txtRemark1.Text = SASDGetValue(gSaSc, lngSout, "REMARK1")
   txtRemark2.Text = SASDGetValue(gSaSc, lngSout, "REMARK2")
   txtRemark3.Text = SASDGetValue(gSaSc, lngSout, "REMARK3")
   txtRemark4.Text = SASDGetValue(gSaSc, lngSout, "REMARK4")
   txtRemark5.Text = SASDGetValue(gSaSc, lngSout, "REMARK5")
   
   cboCommittee1Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   txtCommittee1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   cboCommittee1Res.listindex = DecodeCommittee1Res(SASDGetValue(gSaSc, lngSout, "COMMITTEE1_RES"))
   cboCommittee2Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   txtCommittee2Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   cboCommittee2Res.listindex = DecodeCommittee2Res(SASDGetValue(gSaSc, lngSout, "COMMITTEE2_RES"))
   cboCommittee3Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   txtCommittee3Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   cboCommittee3Res.listindex = DecodeCommittee3Res(SASDGetValue(gSaSc, lngSout, "COMMITTEE3_RES"))
   
   cboCommittee1G1Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_G1_NAME")
   txtCommittee1G1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_G1_POS")
   cboCommittee2G1Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_G1_NAME")
   txtCommittee2G1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_G1_POS")
   cboCommittee3G1Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_G1_NAME")
   txtCommittee3G1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_G1_POS")
   
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   mReqStatus = SASDGetValue(gSaSc, lngSout, "REQ_STATUS")
   mReqBgStep = SASDGetValue(gSaSc, lngSout, "REQ_BG_STEP")
   mModulePrice = SASDGetValue(gSaSc, lngSout, "MODULE_PRICE")
   cboModule.listindex = DecodeModulePrice(mModulePrice)

   lblReqStatus.Caption = "สถานะ - " & DecodeReqStatus(mReqStatus)

   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   chkReqBgStep.value = IIf(mReqBgStep = "Y", vbChecked, vbUnchecked)
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_SEQUENCE, "F101_ORDER_N")
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_LAST_PRICE_DATE, "LAST_PRICE_DATE")
      Call .SetValue(GCOL.C_LAST_PRICE, "LAST_PRICE")
      Call .SetValue(GCOL.C_QUOTATION_PRICE, "QUOTATION_PRICE")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = .GetValue(GCOL.C_SEQUENCE)
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_LAST_PRICE_DATE) = ThaiDate(.GetValue(GCOL.C_LAST_PRICE_DATE))
         strData(GCOL.C_QUOTATION_PRICE) = Format_Number(.GetValue(GCOL.C_QUOTATION_PRICE))
         strData(GCOL.C_TOTAL_QUOTATION_PRICE) = Format_Number(CDbl(strData(GCOL.C_QUOTATION_PRICE)) * CDbl(strData(GCOL.C_QUANTITY)))
         strTmp = .GetValue(GCOL.C_LAST_PRICE)
         strData(GCOL.C_LAST_PRICE) = IIf(Len(strTmp) = 0, "", Format_Number(strTmp))
         
         If Len(strData(GCOL.C_LAST_PRICE)) <> 0 Then
            If Len(txtVatRate.Text) = 0 Then
               dblVatRate = 0
            Else
               dblVatRate = CDbl(txtVatRate.Text)
            End If
            
            dblLastPrice = CDbl(strData(GCOL.C_LAST_PRICE))
            
            Select Case cboVatType.listindex
               Case CBO_VAT_TYPE_INCLUDE_VAT
                  strData(GCOL.C_TMP_LAST_PRICE) = strData(GCOL.C_LAST_PRICE)
                  strData(GCOL.C_TMP_LAST_PRICE_NOVAT) = Format_Number((dblLastPrice * 100) / (100 + dblVatRate))
               Case CBO_VAT_TYPE_EXCLUDE_VAT, CBO_VAT_TYPE_NO_VAT
                  strData(GCOL.C_TMP_LAST_PRICE) = Format_Number(dblLastPrice + (dblLastPrice * (dblVatRate / 100)))
                  strData(GCOL.C_TMP_LAST_PRICE_NOVAT) = strData(GCOL.C_LAST_PRICE)
            End Select
         Else
               strData(GCOL.C_TMP_LAST_PRICE) = ""
               strData(GCOL.C_TMP_LAST_PRICE_NOVAT) = ""
         End If
         
         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   GetF101 = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Private Function InsertF101() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strTmp As String
   
   Dim strOrgID As String
   Dim strF101No As String
   Dim strF101Date As String
   Dim strBudgetYear As String
   Dim strInform As String
   Dim strSubject As String
   Dim strReason As String
   Dim strReqType As String
   Dim strProcureMethod As String
   Dim strProcureReason As String
   Dim strExpectPrice As String
   Dim strExpectDate As String
   Dim strExpectDateType As String
   Dim strProposeName As String
   Dim strProposePos As String
   Dim strProposeDate As String
   Dim strControlBudgetName As String
   Dim strControlBudgetPos As String
   Dim strControlBudgetDate As String
   Dim strAuditName As String
   Dim strAuditPos As String
   Dim strAuditDate As String
   Dim strApproveName As String
   Dim strApprovePos As String
   Dim strApproveDate As String
   Dim strCommittee1Name As String
   Dim strCommittee1Pos As String
   Dim strCommittee1Res As String
   Dim strCommittee2Name As String
   Dim strCommittee2Pos As String
   Dim strCommittee2Res As String
   Dim strCommittee3Name As String
   Dim strCommittee3Pos As String
   Dim strCommittee3Res As String
   Dim strRemark1 As String
   Dim strRemark2 As String
   Dim strRemark3 As String
   Dim strRemark4 As String
   Dim strRemark5 As String
   Dim strCommittee1G1Name As String
   Dim strCommittee1G1Pos As String
   Dim strCommittee2G1Name As String
   Dim strCommittee2G1Pos As String
   Dim strCommittee3G1Name As String
   Dim strCommittee3G1Pos As String
   Dim strVatType As String
   Dim strVatRate As String
   Dim strTotList As String
   Dim strTotAmount As String
   Dim strTotAmountNoVat As String
   
   Dim strF102RowCount As String
   Dim strF102ID As String
   
   Dim strRowCount As String
   Dim strOfficeMatID As String
   Dim strF101OrderNo As String
   Dim strUnitID As String
   Dim strQuantity As String
   Dim strLastPriceDate As String
   Dim strLastPrice As String
   Dim strQuotationPrice As String
   
   Dim strReqBgStep As String
   Dim strModulePrice As String
   
   InsertF101 = False
   
   strServiceName = "E10_InsF101"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF101No = Trim$(txtF101No.Text)
   strF101Date = DateDMY2YMD(mskDate(CA_F101_DATE).Text)
   strBudgetYear = GetBudgetYear(mskDate(CA_F101_DATE).Text)
   strInform = Trim$(txtInform.Text)
   strSubject = Trim$(txtSubject.Text)
   strReason = Trim$(txtReason.Text)
   strReqType = EncodeReqType(cboReqType.listindex)
   strModulePrice = EncodeModulePrice(cboModule.listindex)
   strProcureMethod = EncodeProcureMethod(cboProcureMethod.listindex)
   strProcureReason = Trim$(txtProcureReason.Text)
   strExpectPrice = Format_Number(Trim$(txtExpectPrice.Text), 2, False)
   strExpectDate = Format_Number(Trim$(txtExpectDate.Text), 0, False)
   strExpectDateType = EncodeExpectDateType(cboExpectDateType.listindex)
   strProposeName = Trim$(cboProposeName.Text)
   strProposePos = Trim$(txtProposePos.Text)
   strProposeDate = DateDMY2YMD(mskDate(CA_PROPOSE_DATE).Text)
   strControlBudgetName = Trim$(cboControlBudgetName.Text)
   strControlBudgetPos = Trim$(txtControlBudgetPos.Text)
   strControlBudgetDate = DateDMY2YMD(mskDate(CA_CONTROL_BUDGET_DATE).Text)
   strAuditName = Trim$(cboAuditName.Text)
   strAuditPos = Trim$(txtAuditPos.Text)
   strAuditDate = DateDMY2YMD(mskDate(CA_AUDIT_DATE).Text)
   strApproveName = Trim$(cboApproveName.Text)
   strApprovePos = Trim$(txtApprovePos.Text)
   strApproveDate = DateDMY2YMD(mskDate(CA_APPROVE_DATE).Text)
   strCommittee1Name = Trim$(cboCommittee1Name.Text)
   strCommittee1Pos = Trim$(txtCommittee1Pos.Text)
   strCommittee1Res = EncodeCommittee1Res(cboCommittee1Res.listindex)
   strCommittee2Name = Trim$(cboCommittee2Name.Text)
   strCommittee2Pos = Trim$(txtCommittee2Pos.Text)
   strCommittee2Res = EncodeCommittee2Res(cboCommittee2Res.listindex)
   strCommittee3Name = Trim$(cboCommittee3Name.Text)
   strCommittee3Pos = Trim$(txtCommittee3Pos.Text)
   strCommittee3Res = EncodeCommittee3Res(cboCommittee3Res.listindex)
   strRemark1 = Trim$(txtRemark1.Text)
   strRemark2 = Trim$(txtRemark2.Text)
   strRemark3 = Trim$(txtRemark3.Text)
   strRemark4 = Trim$(txtRemark4.Text)
   strRemark5 = Trim$(txtRemark5.Text)
   strCommittee1G1Name = Trim$(cboCommittee1G1Name.Text)
   strCommittee1G1Pos = Trim$(txtCommittee1G1Pos.Text)
   strCommittee2G1Name = Trim$(cboCommittee2G1Name.Text)
   strCommittee2G1Pos = Trim$(txtCommittee2G1Pos.Text)
   strCommittee3G1Name = Trim$(cboCommittee3G1Name.Text)
   strCommittee3G1Pos = Trim$(txtCommittee3G1Pos.Text)
   strVatType = EncodeVatType(cboVatType.listindex)
   strVatRate = IIf(strVatType = VAT_TYPE_NO_VAT, "0", Trim$(txtVatRate.Text))
   strTotList = Trim$(CStr(mcArray.ItemCount))
   strTotAmount = Format_Number(Trim$(txtTotalAmount.Text), 2, False)
   strTotAmountNoVat = Format_Number(Trim$(txtTotalAmountNoVat.Text), 2, False)
   
   'strReqBgStep = IIf(chkReqBgStep.value = vbChecked, "Y", "N")
   strReqBgStep = IIf(GetReqBgStep() = True, "Y", "N")
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F101_NO", strF101No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F101_DATE", strF101Date) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "INFORM", strInform) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SUBJECT", strSubject) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REASON", strReason) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", strReqType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MODULE_PRICE", strModulePrice) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PROCURE_METHOD", strProcureMethod) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PROCURE_REASON", strProcureReason) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EXPECT_PRICE", strExpectPrice) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EXPECT_DATE", strExpectDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EXPECT_DATE_TYPE", strExpectDateType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PROPOSE_NAME", strProposeName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PROPOSE_POS", strProposePos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PROPOSE_DATE", strProposeDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CONTROL_BUDGET_NAME", strControlBudgetName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CONTROL_BUDGET_POS", strControlBudgetPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CONTROL_BUDGET_DATE", strControlBudgetDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_NAME", strAuditName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_POS", strAuditPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_DATE", strAuditDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_NAME", strApproveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_POS", strApprovePos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_DATE", strApproveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_NAME", strCommittee1Name) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_POS", strCommittee1Pos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_RES", strCommittee1Res) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_NAME", strCommittee2Name) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_POS", strCommittee2Pos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_RES", strCommittee2Res) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_NAME", strCommittee3Name) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_POS", strCommittee3Pos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_RES", strCommittee3Res) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK1", strRemark1) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK2", strRemark2) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK3", strRemark3) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK4", strRemark4) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK5", strRemark5) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_G1_NAME", strCommittee1G1Name) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_G1_POS", strCommittee1G1Pos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_G1_NAME", strCommittee2G1Name) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_G1_POS", strCommittee2G1Pos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_G1_NAME", strCommittee3G1Name) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_G1_POS", strCommittee3G1Pos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "VAT_TYPE", strVatType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "VAT_RATE", strVatRate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TOT_LIST", strTotList) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT", strTotAmount) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT_NOVAT", strTotAmountNoVat) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQ_BG_STEP", strReqBgStep) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArrayF102.ItemCount
      strF102ID = mCArrayF102(i, GCOL_FOR_BUY.C_F102_ID)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "F102_ID", strF102ID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strF102RowCount = Trim$(CStr(mCArrayF102.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "F102_ROW_COUNT", strF102RowCount) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mcArray.ItemCount
      strOfficeMatID = mcArray(i, GCOL.C_OFFICE_MAT_ID)
      strF101OrderNo = Format_Number(mcArray(i, GCOL.C_SEQUENCE), 0, False)
      strUnitID = mcArray(i, GCOL.C_UNIT_ID)
      strQuantity = Format_Number(mcArray(i, GCOL.C_QUANTITY), 0, False)
      strLastPriceDate = DateDMY2YMD(mcArray(i, GCOL.C_LAST_PRICE_DATE))
      strTmp = mcArray(i, GCOL.C_LAST_PRICE)
      strLastPrice = IIf(Len(strTmp) = 0, "", Format_Number(strTmp, 2, False))
      strQuotationPrice = Format_Number(mcArray(i, GCOL.C_QUOTATION_PRICE), 2, False)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "F101_ORDER_N", strF101OrderNo, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", strUnitID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "LAST_PRICE_DATE", strLastPriceDate, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "LAST_PRICE", strLastPrice, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUOTATION_PRICE", strQuotationPrice, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strRowCount = Trim$(CStr(mcArray.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_F101_NO Then
         mLock.UnlockUI
         If txtF101No.Enabled And txtF101No.Visible Then
            txtF101No.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertF101 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertF101")
   Err.Raise gErrhandler.LastErrNo, "InsertF101", gErrhandler.LastErrMsg
End Function

Private Function UpdateF101() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Long
   Dim strTmp As String
   
   Dim strF101ID As String
   Dim strOrgID As String
   Dim strF101No As String
   Dim strF101Date As String
   Dim strBudgetYear As String
   Dim strInform As String
   Dim strSubject As String
   Dim strReason As String
   Dim strReqType As String
   Dim strProcureMethod As String
   Dim strProcureReason As String
   Dim strExpectPrice As String
   Dim strExpectDate As String
   Dim strExpectDateType As String
   Dim strProposeName As String
   Dim strProposePos As String
   Dim strProposeDate As String
   Dim strControlBudgetName As String
   Dim strControlBudgetPos As String
   Dim strControlBudgetDate As String
   Dim strAuditName As String
   Dim strAuditPos As String
   Dim strAuditDate As String
   Dim strApproveName As String
   Dim strApprovePos As String
   Dim strApproveDate As String
   Dim strCommittee1Name As String
   Dim strCommittee1Pos As String
   Dim strCommittee1Res As String
   Dim strCommittee2Name As String
   Dim strCommittee2Pos As String
   Dim strCommittee2Res As String
   Dim strCommittee3Name As String
   Dim strCommittee3Pos As String
   Dim strCommittee3Res As String
   Dim strRemark1 As String
   Dim strRemark2 As String
   Dim strRemark3 As String
   Dim strRemark4 As String
   Dim strRemark5 As String
   Dim strCommittee1G1Name As String
   Dim strCommittee1G1Pos As String
   Dim strCommittee2G1Name As String
   Dim strCommittee2G1Pos As String
   Dim strCommittee3G1Name As String
   Dim strCommittee3G1Pos As String
   Dim strVatType As String
   Dim strVatRate As String
   Dim strTotList As String
   Dim strTotAmount As String
   Dim strTotAmountNoVat As String
   
   Dim strF102RowCount As String
   Dim strF102ID As String
   
   Dim strRowCount As String
   Dim strOfficeMatID As String
   Dim strF101OrderNo As String
   Dim strUnitID As String
   Dim strQuantity As String
   Dim strLastPriceDate As String
   Dim strLastPrice As String
   Dim strQuotationPrice As String
   
   Dim strReqBgStep As String
   Dim strModulePrice As String

   UpdateF101 = False
   
   strServiceName = "E10_UpdF101"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF101ID = mF101ID
   strOrgID = gUser.ORG_ID
   strF101No = Trim$(txtF101No.Text)
   strF101Date = DateDMY2YMD(mskDate(CA_F101_DATE).Text)
   strBudgetYear = GetBudgetYear(mskDate(CA_F101_DATE).Text)
   strInform = Trim$(txtInform.Text)
   strSubject = Trim$(txtSubject.Text)
   strReason = Trim$(txtReason.Text)
   strProcureReason = Trim$(txtProcureReason.Text)
   strExpectPrice = Format_Number(Trim$(txtExpectPrice.Text), 2, False)
   strExpectDate = Format_Number(Trim$(txtExpectDate.Text), 0, False)
   strExpectDateType = EncodeExpectDateType(cboExpectDateType.listindex)
   strProposeName = Trim$(cboProposeName.Text)
   strProposePos = Trim$(txtProposePos.Text)
   strProposeDate = DateDMY2YMD(mskDate(CA_PROPOSE_DATE).Text)
   strControlBudgetName = Trim$(cboControlBudgetName.Text)
   strControlBudgetPos = Trim$(txtControlBudgetPos.Text)
   strControlBudgetDate = DateDMY2YMD(mskDate(CA_CONTROL_BUDGET_DATE).Text)
   strAuditName = Trim$(cboAuditName.Text)
   strAuditPos = Trim$(txtAuditPos.Text)
   strAuditDate = DateDMY2YMD(mskDate(CA_AUDIT_DATE).Text)
   strApproveName = Trim$(cboApproveName.Text)
   strApprovePos = Trim$(txtApprovePos.Text)
   strApproveDate = DateDMY2YMD(mskDate(CA_APPROVE_DATE).Text)
   strCommittee1Name = Trim$(cboCommittee1Name.Text)
   strCommittee1Pos = Trim$(txtCommittee1Pos.Text)
   strCommittee1Res = EncodeCommittee1Res(cboCommittee1Res.listindex)
   strCommittee2Name = Trim$(cboCommittee2Name.Text)
   strCommittee2Pos = Trim$(txtCommittee2Pos.Text)
   strCommittee2Res = EncodeCommittee2Res(cboCommittee2Res.listindex)
   strCommittee3Name = Trim$(cboCommittee3Name.Text)
   strCommittee3Pos = Trim$(txtCommittee3Pos.Text)
   strCommittee3Res = EncodeCommittee3Res(cboCommittee3Res.listindex)
   strRemark1 = Trim$(txtRemark1.Text)
   strRemark2 = Trim$(txtRemark2.Text)
   strRemark3 = Trim$(txtRemark3.Text)
   strRemark4 = Trim$(txtRemark4.Text)
   strRemark5 = Trim$(txtRemark5.Text)
   strCommittee1G1Name = Trim$(cboCommittee1G1Name.Text)
   strCommittee1G1Pos = Trim$(txtCommittee1G1Pos.Text)
   strCommittee2G1Name = Trim$(cboCommittee2G1Name.Text)
   strCommittee2G1Pos = Trim$(txtCommittee2G1Pos.Text)
   strCommittee3G1Name = Trim$(cboCommittee3G1Name.Text)
   strCommittee3G1Pos = Trim$(txtCommittee3G1Pos.Text)
   strVatType = EncodeVatType(cboVatType.listindex)
   strVatRate = IIf(strVatType = VAT_TYPE_NO_VAT, "0", Trim$(txtVatRate.Text))
   strTotAmount = Format_Number(Trim$(txtTotalAmount.Text), 2, False)
   strTotAmountNoVat = Format_Number(Trim$(txtTotalAmountNoVat.Text), 2, False)
   'strReqBgStep = IIf(chkReqBgStep.value = vbChecked, "Y", "N")
   strReqBgStep = IIf(GetReqBgStep() = True, "Y", "N")
   
   strModulePrice = EncodeModulePrice(cboModule.listindex)
   strProcureMethod = EncodeProcureMethod(cboProcureMethod.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", strF101ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_NO", strF101No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_DATE", strF101Date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "INFORM", strInform) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SUBJECT", strSubject) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REASON", strReason) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCURE_REASON", strProcureReason) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXPECT_PRICE", strExpectPrice) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXPECT_DATE", strExpectDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXPECT_DATE_TYPE", strExpectDateType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROPOSE_NAME", strProposeName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROPOSE_POS", strProposePos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROPOSE_DATE", strProposeDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONTROL_BUDGET_NAME", strControlBudgetName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONTROL_BUDGET_POS", strControlBudgetPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CONTROL_BUDGET_DATE", strControlBudgetDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_NAME", strAuditName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_POS", strAuditPos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "AUDIT_DATE", strAuditDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_NAME", strApproveName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_POS", strApprovePos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_DATE", strApproveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_NAME", strCommittee1Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_POS", strCommittee1Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_RES", strCommittee1Res) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_NAME", strCommittee2Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_POS", strCommittee2Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_RES", strCommittee2Res) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_NAME", strCommittee3Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_POS", strCommittee3Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_RES", strCommittee3Res) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK1", strRemark1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK2", strRemark2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK3", strRemark3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK4", strRemark4) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK5", strRemark5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_G1_NAME", strCommittee1G1Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE1_G1_POS", strCommittee1G1Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_G1_NAME", strCommittee2G1Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE2_G1_POS", strCommittee2G1Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_G1_NAME", strCommittee3G1Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "COMMITTEE3_G1_POS", strCommittee3G1Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "VAT_TYPE", strVatType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "VAT_RATE", strVatRate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT", strTotAmount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOT_AMOUNT_NOVAT", strTotAmountNoVat) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_BG_STEP", strReqBgStep) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "MODULE_PRICE", strModulePrice) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCURE_METHOD", strProcureMethod) Then GoTo BEFORE_EXIT

   For i = 1 To mcArray.ItemCount
      strOfficeMatID = mcArray(i, GCOL.C_OFFICE_MAT_ID)
      strF101OrderNo = Format_Number(mcArray(i, GCOL.C_SEQUENCE), 0, False)
      strUnitID = mcArray(i, GCOL.C_UNIT_ID)
      strQuantity = Format_Number(mcArray(i, GCOL.C_QUANTITY), 0, False)
      strLastPriceDate = DateDMY2YMD(mcArray(i, GCOL.C_LAST_PRICE_DATE))
      strTmp = mcArray(i, GCOL.C_LAST_PRICE)
      strLastPrice = IIf(Len(strTmp) = 0, "", Format_Number(strTmp, 2, False))
      strQuotationPrice = Format_Number(mcArray(i, GCOL.C_QUOTATION_PRICE), 2, False)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "F101_ORDER_N", strF101OrderNo, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "UNIT_ID", strUnitID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUANTITY", strQuantity, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "LAST_PRICE_DATE", strLastPriceDate, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "LAST_PRICE", strLastPrice, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, lngSin, "QUOTATION_PRICE", strQuotationPrice, i - 1) Then GoTo BEFORE_EXIT

   Next i
   
   strRowCount = Trim$(CStr(mcArray.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_F101_NO Then
         mLock.UnlockUI
         If txtF101No.Enabled And txtF101No.Visible Then
            txtF101No.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   UpdateF101 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF101")
   Err.Raise gErrhandler.LastErrNo, "UpdateF101", gErrhandler.LastErrMsg
End Function

Private Function DeleteF101() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF101ID As String
   Dim strOrgID As String
   
   DeleteF101 = False
   
   strServiceName = "E10_DelF101"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF101ID = mF101ID
   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", strF101ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteF101 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF101")
   Err.Raise gErrhandler.LastErrNo, "DeleteF101", gErrhandler.LastErrMsg
End Function

Private Function UpdateF101AccStatus(ByVal pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strF101ID As String
   Dim strOrgID As String
   Dim strReqStatus As String
   
   UpdateF101AccStatus = False
   
   strServiceName = "E10_UpdF101AccStatus"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = pServiceOption
   strF101ID = mF101ID
   strOrgID = gUser.ORG_ID
   strReqStatus = REQ_STATUS_REQUEST_RESERVE
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "F101_ID", strF101ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_STATUS", strReqStatus) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateF101AccStatus = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF101AccStatus")
   Err.Raise gErrhandler.LastErrNo, "UpdateF101AccStatus", gErrhandler.LastErrMsg
End Function

Private Function ListF102ForBuy() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strFlagRequest As String
   
   ListF102ForBuy = False
   
   strServiceName = "E10_LstF102ForBuy"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strFlagRequest = EncodeFlagRequest(cboReqType.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_REQUEST", strFlagRequest) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      If lngRetCode = RET_DATA_NOT_FOUND Then
         MsgBox "เอกสาร พ.1-02 ได้ถูกเลือกไปหมดแล้ว", vbInformation, MSG_TITLE_INFORMATION
         GoTo BEFORE_EXIT
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set frmSearchF102 = New frmEMSSA44
   frmSearchF102.P_SOUT = lngSout
   Set frmSearchF102.P_CGRD_ARRAY = mCArrayF102
   Load frmSearchF102
   frmSearchF102.Show vbModal
   
   If Not frmSearchF102.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   ListF102ForBuy = True
   
BEFORE_EXIT:
   If Not frmSearchF102 Is Nothing Then Unload frmSearchF102: Set frmSearchF102 = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListF102ForBuy")
   Err.Raise gErrhandler.LastErrNo, "ListF102ForBuy", gErrhandler.LastErrMsg
End Function

Private Function GetF102ForBuy() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   
   Dim strOrgID As String
   
   Dim strRowCount As String
   Dim strF102ID As String
   Dim strF101Date As String

   GetF102ForBuy = False
   
   strServiceName = "E10_GetF102ForBuy"
   
   mcArray.Clear
   mCGridEx.Rebind
   Call ClearSubData
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If

   If mskDate(CA_F101_DATE).Text = gConstMskDate Then
      strF101Date = DateDMY2YMD(left$(GetServerUserDate(), 10))
   Else
      strF101Date = DateDMY2YMD(mskDate(CA_F101_DATE).Text)
   End If

   If Not SASDAddVar(gSaSc, lngSin, "F101_DATE", strF101Date) Then
      GoTo BEFORE_EXIT
   End If

   For i = 1 To mCArrayF102.ItemCount
      strF102ID = mCArrayF102(i, GCOL_FOR_BUY.C_F102_ID)
      
      If Not SASDAddVar_Array(gSaSc, lngSin, "F102_ID", strF102ID, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   strRowCount = Trim$(CStr(mCArrayF102.ItemCount))
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", strRowCount) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   txtProcureRefNo.Text = SASDGetValue(gSaSc, lngSout, "PROCURE_REF_NO")
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "F102_ROW_COUNT"))
   ReDim mF102ID(lngRowCount) As String
   
   For i = 0 To lngRowCount - 1
      mF102ID(i) = SASDGetValue_Array(gSaSc, lngSout, "F102_ID", i)
   Next i
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY_NEW")
      Call .SetValue(GCOL.C_LAST_PRICE_DATE, "LAST_PRICE_DATE")
      Call .SetValue(GCOL.C_TMP_LAST_PRICE, "LAST_PRICE")
      Call .SetValue(GCOL.C_TMP_LAST_PRICE_NOVAT, "LAST_PRICE_NOVAT")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = i
         strData(GCOL.C_OFFICE_MAT_ID) = .GetValue(GCOL.C_OFFICE_MAT_ID)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         strData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         strData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         strData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         strData(GCOL.C_OFFICE_MAT_MAKE_ID) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_ID)
         strData(GCOL.C_OFFICE_MAT_MAKE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_CODE)
         strData(GCOL.C_OFFICE_MAT_MAKE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_MAKE_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0, True)
         strData(GCOL.C_LAST_PRICE_DATE) = ThaiDate(.GetValue(GCOL.C_LAST_PRICE_DATE))
         strTmp = .GetValue(GCOL.C_TMP_LAST_PRICE)
         strData(GCOL.C_TMP_LAST_PRICE) = IIf(Len(strTmp) = 0, "", Format_Number(strTmp))
         strTmp = .GetValue(GCOL.C_TMP_LAST_PRICE_NOVAT)
         strData(GCOL.C_TMP_LAST_PRICE_NOVAT) = IIf(Len(strTmp) = 0, "", Format_Number(strTmp))
         
         Select Case cboVatType.listindex
            Case CBO_VAT_TYPE_INCLUDE_VAT
               strData(GCOL.C_LAST_PRICE) = strData(GCOL.C_TMP_LAST_PRICE)
            Case CBO_VAT_TYPE_EXCLUDE_VAT, CBO_VAT_TYPE_NO_VAT
               strData(GCOL.C_LAST_PRICE) = strData(GCOL.C_TMP_LAST_PRICE_NOVAT)
         End Select
         
         strData(GCOL.C_QUOTATION_PRICE) = ""
         strData(GCOL.C_TOTAL_QUOTATION_PRICE) = ""
         
         If Not mcArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   GetF102ForBuy = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF102ForBuy")
   Err.Raise gErrhandler.LastErrNo, "GetF102ForBuy", gErrhandler.LastErrMsg
End Function

Private Function CheckStockF101() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strF101Date As String
   Dim strOfficeMatID As String
   
   CheckStockF101 = False
   
   strServiceName = "E10_CheckStockF101"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF101Date = DateDMY2YMD(mskDate(CA_F101_DATE).Text)
   strOfficeMatID = mcArray(grdData.row, GCOL.C_OFFICE_MAT_ID)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F101_DATE", strF101Date) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_ID", strOfficeMatID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, , , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   CheckStockF101 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CheckStockF101")
   Err.Raise gErrhandler.LastErrNo, "CheckStockF101", gErrhandler.LastErrMsg
End Function

Private Function GetVat() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strVatDate As String
   
   GetVat = False
   
   strServiceName = "E6_GetVat"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strVatDate = DateDMY2YMD(mskDate(CA_F101_DATE).Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "VAT_DATE", strVatDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   txtVatRate.Text = SASDGetValue(gSaSc, lngSout, "VAT_RATE")
   
   GetVat = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetVat")
   Err.Raise gErrhandler.LastErrNo, "GetVat", gErrhandler.LastErrMsg
End Function


