VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS306 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   6750
      TabIndex        =   95
      Top             =   6705
      Width           =   2025
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2700
      TabIndex        =   87
      Top             =   6705
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6705
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9030
      TabIndex        =   8
      Top             =   6705
      Visible         =   0   'False
      Width           =   1300
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์เช็ค"
      Height          =   375
      Left            =   5400
      TabIndex        =   7
      Top             =   6705
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4050
      TabIndex        =   6
      Top             =   6705
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   5
      Top             =   6705
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   11
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraRefReqFlagNo 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   1485
         Left            =   90
         TabIndex        =   37
         Top             =   1500
         Width           =   11505
         Begin VB.CommandButton cmdReceiveCheque 
            Caption         =   "..."
            Height          =   315
            Left            =   6375
            TabIndex        =   89
            TabStop         =   0   'False
            Top             =   1080
            Width           =   375
         End
         Begin VB.OptionButton optRefChequeFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จัดทำเช็คเพื่อจ่ายผู้ขอถอนคืนเงิน "
            Height          =   315
            Index           =   3
            Left            =   1485
            TabIndex        =   88
            Top             =   1080
            Width           =   2655
         End
         Begin VB.CommandButton cmdRcpTf 
            Caption         =   "..."
            Height          =   315
            Left            =   10980
            TabIndex        =   86
            Top             =   720
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRcpTf 
            Height          =   315
            Left            =   9450
            TabIndex        =   85
            Top             =   720
            Width           =   1515
            _ExtentX        =   2672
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
         Begin VB.CommandButton cmdRefA2Cheque 
            Caption         =   "..."
            Height          =   315
            Left            =   7905
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton cmdRefCheque 
            Caption         =   "..."
            Height          =   315
            Left            =   6360
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   375
            Width           =   375
         End
         Begin VB.OptionButton optRefChequeFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เช็ค / เงินโอนจากระบบรายได้ที่ต้องการเปลี่ยนชื่อสั่งจ่าย"
            Height          =   315
            Index           =   2
            Left            =   1485
            TabIndex        =   40
            Top             =   720
            Width           =   4215
         End
         Begin VB.OptionButton optRefChequeFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จัดทำเช็คทดแทนใบเดิม"
            Height          =   315
            Index           =   1
            Left            =   1485
            TabIndex        =   39
            Top             =   375
            Width           =   2175
         End
         Begin VB.OptionButton optRefChequeFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จัดทำเช็คใบใหม่"
            Height          =   315
            Index           =   0
            Left            =   1485
            TabIndex        =   38
            Top             =   30
            Width           =   1845
         End
         Begin EMS.SmartTextBox txtRefCheque 
            Height          =   315
            Left            =   5130
            TabIndex        =   42
            Top             =   375
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtRefA2Cheque 
            Height          =   315
            Left            =   6675
            TabIndex        =   45
            Top             =   720
            Width           =   1200
            _ExtentX        =   2117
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
         Begin EMS.SmartTextBox txtReceiveCheque 
            Height          =   315
            Left            =   5145
            TabIndex        =   90
            Top             =   1080
            Width           =   1200
            _ExtentX        =   2117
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
         Begin VB.Label lblDetail 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงเอกสารขอถอนคืนเลขที่: "
            Height          =   195
            Left            =   6840
            TabIndex        =   92
            Top             =   1140
            Width           =   2100
         End
         Begin VB.Label lblRvCheque 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ครับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4245
            TabIndex        =   91
            Top             =   1140
            Width           =   840
         End
         Begin VB.Label labRcp 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบเสร็จ"
            Height          =   195
            Left            =   8505
            TabIndex        =   84
            Top             =   780
            Width           =   900
         End
         Begin VB.Label lblRefA2Cheque 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5970
            TabIndex        =   46
            Top             =   780
            Width           =   645
         End
         Begin VB.Label lblRefCheque 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็คใบเดิม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3945
            TabIndex        =   43
            Top             =   435
            Width           =   1125
         End
      End
      Begin VB.Frame fraMrege 
         BackColor       =   &H00E0E0E0&
         Caption         =   "อ้างอิงเช็คค่าจ้างเลขที่"
         Height          =   1605
         Left            =   210
         TabIndex        =   80
         Top             =   1860
         Width           =   11280
         Begin VB.CommandButton cmdMoveDown 
            Caption         =   "เลื่อนลง"
            Height          =   285
            Left            =   9855
            TabIndex        =   94
            Top             =   1170
            Width           =   1320
         End
         Begin VB.CommandButton cmdMoveUp 
            Caption         =   "เลื่อนขึ้น"
            Height          =   285
            Left            =   9855
            TabIndex        =   93
            Top             =   855
            Width           =   1320
         End
         Begin VB.CommandButton cmdDelCheque 
            Caption         =   "ลบรายการ"
            Height          =   285
            Left            =   9855
            TabIndex        =   83
            Top             =   540
            Width           =   1320
         End
         Begin VB.CommandButton cmdAddCheque 
            Caption         =   "เพิ่มรายการ"
            Height          =   285
            Left            =   9855
            TabIndex        =   82
            Top             =   225
            Width           =   1320
         End
         Begin GridEX20.GridEX grdMergeCq 
            Height          =   1185
            Left            =   90
            TabIndex        =   81
            Top             =   270
            Width           =   9735
            _ExtentX        =   17171
            _ExtentY        =   2090
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmACCS306.frx":0000
            FormatStyle(2)  =   "frmACCS306.frx":015C
            FormatStyle(3)  =   "frmACCS306.frx":020C
            FormatStyle(4)  =   "frmACCS306.frx":02C0
            FormatStyle(5)  =   "frmACCS306.frx":0398
            FormatStyle(6)  =   "frmACCS306.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmACCS306.frx":0530
         End
      End
      Begin VB.Frame fraRefPV 
         BackColor       =   &H00FFFFC0&
         BorderStyle     =   0  'None
         Height          =   345
         Left            =   90
         TabIndex        =   59
         Top             =   1860
         Width           =   11505
         Begin VB.Frame fraPVDetail 
            BackColor       =   &H00FFFFFF&
            Height          =   1245
            Left            =   6330
            TabIndex        =   65
            Top             =   330
            Width           =   5115
            Begin VB.CommandButton cmdEditDetail 
               Caption         =   "แก้ไขรายการ"
               Height          =   285
               Left            =   3480
               TabIndex        =   66
               Top             =   900
               Width           =   1300
            End
            Begin EMS.SmartTextBox txtExpense 
               Height          =   315
               Left            =   1680
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   150
               Width           =   3225
               _ExtentX        =   5689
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
            Begin EMS.SmartTextBox txtDebitAmt 
               Height          =   315
               Left            =   1680
               TabIndex        =   68
               TabStop         =   0   'False
               Top             =   510
               Width           =   1605
               _ExtentX        =   2831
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
            Begin EMS.SmartTextBox txtAmount 
               Height          =   315
               Left            =   1680
               TabIndex        =   69
               Top             =   870
               Width           =   1605
               _ExtentX        =   2831
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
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
            Begin VB.Label lblExpense 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทค่าใช้จ่าย"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   390
               TabIndex        =   72
               Top             =   210
               Width           =   1200
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงินที่เหลืออยู่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   180
               TabIndex        =   71
               Top             =   570
               Width           =   1425
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงินที่จ่าย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   465
               TabIndex        =   70
               Top             =   930
               Width           =   1140
            End
         End
         Begin VB.CommandButton cmdPV 
            Caption         =   "..."
            Height          =   315
            Left            =   2820
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   0
            Width           =   375
         End
         Begin EMS.SmartTextBox txtPVNo 
            Height          =   315
            Left            =   1485
            TabIndex        =   61
            Top             =   0
            Width           =   1305
            _ExtentX        =   2302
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
         Begin EMS.SmartTextBox txtPVRemainAmt 
            Height          =   315
            Left            =   6390
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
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
         Begin GridEX20.GridEX grdPV 
            Height          =   1155
            Left            =   1470
            TabIndex        =   73
            Top             =   420
            Width           =   4830
            _ExtentX        =   8520
            _ExtentY        =   2037
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmACCS306.frx":0708
            FormatStyle(2)  =   "frmACCS306.frx":0864
            FormatStyle(3)  =   "frmACCS306.frx":0914
            FormatStyle(4)  =   "frmACCS306.frx":09C8
            FormatStyle(5)  =   "frmACCS306.frx":0AA0
            FormatStyle(6)  =   "frmACCS306.frx":0B58
            ImageCount      =   0
            PrinterProperties=   "frmACCS306.frx":0C38
         End
         Begin VB.Label lblRemainAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินคงเหลือของเช็คค่าจ้าง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4050
            TabIndex        =   64
            Top             =   60
            Width           =   2265
         End
         Begin VB.Label lblPVNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็คค่าจ้าง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   345
            TabIndex        =   60
            Top             =   0
            Width           =   1065
         End
      End
      Begin VB.Frame fraChequeDetail 
         BackColor       =   &H00C0C0FF&
         BorderStyle     =   0  'None
         Caption         =   "Frame1"
         Height          =   1545
         Left            =   90
         TabIndex        =   33
         Top             =   3510
         Width           =   11505
         Begin EMS.SmartTextBox txtPayee 
            Height          =   315
            Left            =   1485
            TabIndex        =   77
            Top             =   780
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.CommandButton cmdPayee 
            Caption         =   "..."
            Height          =   315
            Left            =   5850
            TabIndex        =   76
            Top             =   780
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   2610
            Style           =   1  'Graphical
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   0
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1485
            TabIndex        =   35
            Top             =   0
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Left            =   1485
            TabIndex        =   47
            Top             =   405
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtBFAmount 
            Height          =   315
            Left            =   1485
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1605
            _ExtentX        =   2831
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
         Begin EMS.SmartTextBox txtChequeAmount 
            Height          =   315
            Left            =   4215
            TabIndex        =   52
            Top             =   1200
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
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
         Begin EMS.SmartTextBox txtCFAmount 
            Height          =   315
            Left            =   6975
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   1200
            Width           =   1605
            _ExtentX        =   2831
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
         Begin VB.Label lblChequeStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ : "
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   3240
            TabIndex        =   75
            Top             =   435
            Width           =   2535
         End
         Begin VB.Label lblAfterBalance 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดยกไป"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6195
            TabIndex        =   55
            Top             =   1260
            Width           =   705
         End
         Begin VB.Label lblChequeAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3375
            TabIndex        =   53
            Top             =   1260
            Width           =   765
         End
         Begin VB.Label lblBeforeBalance 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดยกมา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   750
            TabIndex        =   51
            Top             =   1260
            Width           =   690
         End
         Begin VB.Label lblPayee 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สั่งจ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1005
            TabIndex        =   49
            Top             =   840
            Width           =   435
         End
         Begin VB.Label lblChequeNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เช็ค"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   795
            TabIndex        =   48
            Top             =   465
            Width           =   645
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   1080
            TabIndex        =   36
            Top             =   60
            Width           =   360
         End
      End
      Begin VB.Frame fraChkMerge 
         BackColor       =   &H00FFC0FF&
         BorderStyle     =   0  'None
         Height          =   345
         Left            =   90
         TabIndex        =   78
         Top             =   1500
         Width           =   11505
         Begin VB.CheckBox chkMerge 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมเช็คค่าจ้าง"
            Height          =   285
            Left            =   1500
            TabIndex        =   79
            Top             =   30
            Width           =   1395
         End
      End
      Begin VB.Frame fraCreateName 
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   90
         TabIndex        =   56
         Top             =   5040
         Width           =   11535
         Begin EMS.ComboSelect cboCreateName 
            Height          =   315
            Left            =   1470
            TabIndex        =   58
            Top             =   90
            Width           =   4395
            _ExtentX        =   7752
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
            RoleName        =   "ชื่อผู้จัดทำ"
         End
         Begin VB.Label lblCreateName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้จัดทำ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   57
            Top             =   150
            Width           =   675
         End
      End
      Begin VB.ComboBox cboBookBank 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   795
         Width           =   8265
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Left            =   2265
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   390
         Width           =   375
      End
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   12
         Top             =   6210
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   0
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   3300
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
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
            Left            =   6240
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   9300
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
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
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   16
            Top             =   180
            Width           =   555
         End
         Begin VB.Label lblCreateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   15
            Top             =   180
            Width           =   855
         End
         Begin VB.Label lblUpdateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   14
            Top             =   180
            Width           =   915
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   13
            Top             =   180
            Width           =   735
         End
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2670
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   390
         Width           =   5100
         _ExtentX        =   8996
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
         Height          =   315
         Left            =   1575
         TabIndex        =   19
         Top             =   390
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Frame fraRefReqFlagYes 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   90
         TabIndex        =   26
         Top             =   1500
         Width           =   11505
         Begin VB.CommandButton cmdReqDoc 
            Caption         =   "เลือกรายการ"
            Height          =   315
            Left            =   3210
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   0
            Width           =   1300
         End
         Begin VB.CommandButton cmdReq 
            Caption         =   "..."
            Height          =   315
            Left            =   2820
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   0
            Width           =   375
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Left            =   1485
            TabIndex        =   27
            Top             =   0
            Width           =   1300
            _ExtentX        =   2302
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
         Begin EMS.SmartTextBox txtAvailableAmount 
            Height          =   315
            Left            =   6900
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   0
            Width           =   1605
            _ExtentX        =   2831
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
         Begin VB.Label lblAvailableAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินคงเหลือของฎีกานี้"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4860
            TabIndex        =   32
            Top             =   0
            Width           =   1965
         End
         Begin VB.Label lblReqNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ฎีกา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   28
            Top             =   0
            Width           =   645
         End
      End
      Begin VB.Frame fraRefReqFlag 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   90
         TabIndex        =   23
         Top             =   1170
         Width           =   11505
         Begin VB.OptionButton optRefReqFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงเช็คจากฎีกาเบิกค่าจ้าง"
            Height          =   315
            Index           =   2
            Left            =   2760
            TabIndex        =   74
            Top             =   0
            Width           =   2325
         End
         Begin VB.OptionButton optRefReqFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ไม่อ้างอิงฎีกา"
            Height          =   315
            Index           =   1
            Left            =   5310
            TabIndex        =   25
            Top             =   0
            Width           =   1215
         End
         Begin VB.OptionButton optRefReqFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงฎีกา"
            Height          =   315
            Index           =   0
            Left            =   1485
            TabIndex        =   24
            Top             =   0
            Width           =   1125
         End
      End
      Begin VB.Label lblBookBank 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "บัญชีธนาคาร"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   21
         Top             =   855
         Width           =   900
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   810
         TabIndex        =   20
         Top             =   450
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   10
      Top             =   6705
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   9
      Top             =   6705
      Visible         =   0   'False
      Width           =   1300
   End
End
Attribute VB_Name = "frmACCS306"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS306"
Private Const SCREEN_ID = "ACCS306"
Private Const TITLE_NAME = "จัดทำเช็ค"

Private Const CONST_FIX_POS_CHEQUE_DETAIL_YES = 1990
Private Const CONST_FIX_POS_CHEQUE_DETAIL_NO = 2230

Private Const CA_CHEQUE_DATE = 0
Private Const CA_REF_REQ_FLAG_YES = 0
Private Const CA_REF_REQ_FLAG_NO = 1
Private Const CA_REF_PV_FLAG_YES = 2
Private Const CA_REF_CHEQUE_FLAG_0 = 0
Private Const CA_REF_CHEQUE_FLAG_1 = 1
Private Const CA_REF_CHEQUE_FLAG_2 = 2
Private Const CA_REF_CHEQUE_FLAG_3 = 3
Private Const SRH_OPTION_Q As String = "Q"

Private mMainMode As Enum_ScrMode
Private rpt As clsReport
Private mErrCode As Long
Private mcArrayBookBank As CgrdArray

Private mReqId As String
Private mPVId As String
Private mReqDate As String
Private mPvType As String
Private mReqPerID As String
Private mRefChequeID As String
Private mRefRcpID As String
Private mRefA2ChequeID As String
Private mChequeID As String
Private mFlagACCS303 As Boolean
Private mACCS303_ReqID As String
Private mACCS303_ReqNo As String
Private mACCS303_ReqPerID As String
Private mACCS303_PvType As String
Private mFlagACCS384 As Boolean
Private mACCS384_ReceiveID As String
Private mFlagRefresh As Boolean
Private mFlagClear As Boolean
Private mPrintFlag As Boolean
Private mCashedFlag As Boolean
Private mChequeStatusCancel As Boolean
Private mBookBankId As String
Private mRcpBookBankId As String
Private mRcpBookBankName As String
Private mEstimateTax As String
Private mPvEstimateFlag As String
Private mRefReqFlag As String
Private mMergeFlag As String
Private mOldRefReqFlag As String
Private mChequeAmt As Double
Private mIsChequePay As Boolean
Private mStatus As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private WithEvents mqCGridEx As CGridEX
Attribute mqCGridEx.VB_VarHelpID = -1
Private mqCArray As CgrdArray

Private Enum COL_OFFICER_PAYMENT
   EXP_NAME = 0
   DEBIT_AMT
   AVAILABLE_AMT
   PAY_AMT
   EXP_ID
   ACC_ID
   PAID_AMT
   count
End Enum

Private Enum COL_REF_CQ
   REF_CHEQUE_ID = 0
   REF_CUT_SEQ
   REF_CHEQUE_DATE
   REF_CHEQUE_NO
   REF_REQ_NO
   REF_BUDGET_YEAR
   REF_CHEQUE_AMT
   REF_CHEQUE_CAN_PAY
   REF_COUNT
End Enum

Private WithEvents frmPntDlg As frmPrintDialogWithEvent
Attribute frmPntDlg.VB_VarHelpID = -1

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_FLAG_ACCS303(value As Boolean)
   mFlagACCS303 = value
End Property

Public Property Let P_ACCS303_REQ_NO(value As String)
   mACCS303_ReqNo = value
End Property

Public Property Let P_ACCS303_REQ_ID(value As String)
   mACCS303_ReqID = value
End Property

Public Property Let P_ACCS303_REQ_PER_ID(value As String)
   mACCS303_ReqPerID = value
End Property

Public Property Let P_ACCS303_PV_TYPE(value As String)
   mACCS303_PvType = value
End Property

Public Property Let P_FLAG_ACCS384(value As Boolean)
   mFlagACCS384 = value
End Property

Public Property Let P_ACCS384_RECEIVE_ID(value As String)
   mACCS384_ReceiveID = value
End Property

Private Sub chkMerge_Click()
On Error GoTo ErrHandle

If chkMerge.value = Unchecked Then
   fraMrege.Visible = False
   fraRefPV.Visible = True
   txtPVNo.Text = ""
   txtPVRemainAmt.Text = ""
   fraChequeDetail.Top = 2410
   fraCreateName.Top = 2410 + fraChequeDetail.Height 'CONST_FIX_POS_CHEQUE_DETAIL_YES + fraChequeDetail.Height
   mMergeFlag = "N"
Else
   fraMrege.Visible = True
   fraRefPV.Visible = False
   cmdAddCheque.Enabled = True
   mMergeFlag = "Y"
   
   fraChequeDetail.Top = 3670
   fraCreateName.Top = 3670 + fraChequeDetail.Height 'CONST_FIX_POS_CHEQUE_DETAIL_YES + fraChequeDetail.Height
   
   mqCArray.Clear
   mqCGridEx.Rebind
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkMerge_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'   Dim tmpArray As CgrdArray
   Dim frm As frmACCS306_5
   Dim pData() As String
   Dim mSelChequeId As String
   Dim remainAmt As Double
   Dim i As Long
   Dim j As Long

   Set frm = New frmACCS306_5
'   Set tmpArray = New CgrdArray

' กรณีรวมเช็ค
  mSelChequeId = ""
  If mqCArray.ItemCount <> 0 Then
   For i = 1 To mqCArray.ItemCount
      If i <> 1 Then
         mSelChequeId = mSelChequeId & "," & mqCArray(i, COL_REF_CQ.REF_CHEQUE_ID)
      Else
         mSelChequeId = mqCArray(i, COL_REF_CQ.REF_CHEQUE_ID)
      End If
   Next i
  End If
  
'   Call CloneCGridArray(mqCArray, tmpArray)
   frm.SelChequeId = mSelChequeId
   frm.Show vbModal
   
   If frm.SelectCancel Then GoTo BEFORE_EXIT

   For i = 0 To mcArrayBookBank.ItemCount - 1
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_S Then
         cboBookBank.listindex = i - 1
         Exit For
      End If
   Next

   txtBFAmount.Text = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.USABLE_AMT)
  Call SetOptionByBookBank

  ReDim pData(0 To COL_REF_CQ.REF_COUNT) As String
  pData(COL_REF_CQ.REF_CHEQUE_ID) = frm.ChequeId
  pData(COL_REF_CQ.REF_CUT_SEQ) = mqCArray.ItemCount + 1
  pData(COL_REF_CQ.REF_CHEQUE_DATE) = frm.ChequeDate
  pData(COL_REF_CQ.REF_CHEQUE_NO) = frm.ChequeNo
  pData(COL_REF_CQ.REF_REQ_NO) = frm.reqNO
  pData(COL_REF_CQ.REF_BUDGET_YEAR) = frm.budgetYear
  pData(COL_REF_CQ.REF_CHEQUE_AMT) = frm.chequeAmt
  pData(COL_REF_CQ.REF_CHEQUE_CAN_PAY) = frm.remainAmt
  mqCArray.Add pData
  mqCGridEx.Rebind

  Call OnGridChange
  
  cboBookBank.Enabled = False
  
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 
   Dim Row As Long
   Dim i As Long
   Row = grdMergeCq.Row
   
   If Row < 1 Then GoTo BEFORE_EXIT
   
'   If MsgBox(GetMsg(Delete_Data_Confirm, Frame(0).Caption), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
'      GoTo BEFORE_EXIT
'   End If
   
   mqCArray.Remove (Row)
   For i = 1 To mqCArray.ItemCount
      mqCArray(i, COL_REF_CQ.REF_CUT_SEQ) = i
   Next i
   mqCGridEx.Rebind
   
   grdMergeCq.Row = IIf(Row > mqCArray.ItemCount, mqCArray.ItemCount, Row)
   
   Call OnGridChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   Dim msgStr As String
   msgStr = ""
   If mPrintFlag Then msgStr = " (ที่มีการพิมพ์เช็คแล้ว)"

   
   If MsgBox(GetMsg(Delete_Data_Confirm, "เช็คเลขที่ " & txtChequeNo.Text & msgStr & " "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
      
   If Not DeleteCheque Then GoTo BEFORE_EXIT
   
   Call ClearData

   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdDetail_Click()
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
         frm2.P_DOC_TYPE = "A106"
         frm2.P_DOC_ID = mChequeID
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle

   mCArray(grdPV.Row, COL_OFFICER_PAYMENT.PAY_AMT) = txtAmount.Text
   
   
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

Private Sub cmdMoveDown_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim currGrdRow As Long

   currGrdRow = grdMergeCq.Row
   
   If currGrdRow = grdMergeCq.ItemCount Then GoTo BEFORE_EXIT
   
   Call SwapChequeRows(mqCArray, currGrdRow, currGrdRow + 1)
   
   mqCArray(currGrdRow + 1, COL_REF_CQ.REF_CUT_SEQ) = currGrdRow + 1
   mqCArray(currGrdRow, COL_REF_CQ.REF_CUT_SEQ) = currGrdRow
   
   Call mqCGridEx.RefreshRowIndex(currGrdRow)
   Call mqCGridEx.RefreshRowIndex(currGrdRow + 1)
   
   grdMergeCq.Row = currGrdRow + 1
   
   Call OnGridChange
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMoveDown_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMoveUp_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim currGrdRow As Long

   currGrdRow = grdMergeCq.Row
   
   If currGrdRow < 1 Then GoTo BEFORE_EXIT
   
   Call SwapChequeRows(mqCArray, currGrdRow, currGrdRow - 1)
   
   mqCArray(currGrdRow - 1, COL_REF_CQ.REF_CUT_SEQ) = currGrdRow - 1
   mqCArray(currGrdRow, COL_REF_CQ.REF_CUT_SEQ) = currGrdRow
   
   Call mqCGridEx.RefreshRowIndex(currGrdRow)
   Call mqCGridEx.RefreshRowIndex(currGrdRow - 1)
   
   grdMergeCq.Row = currGrdRow - 1
   
   Call OnGridChange

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMoveUp_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPayee_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS306p
   Dim payName As String
   
   Set frm = New frmACCS306p
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
  payName = frm.P_PAYEE
  txtPayee.Text = payName
 
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPayee_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPV_Click()
On Error GoTo ErrHandle
   Dim i As Integer
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS306_5
   
   Set frm = New frmACCS306_5
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
      
   txtPVNo.Text = frm.ChequeNo
   mPVId = frm.PVId
   mRefChequeID = frm.ChequeId
   'mBookBankId = frm.BookBankId
   txtPVRemainAmt.Text = frm.remainAmt
   txtChequeAmount.Enabled = True
   lblChequeAmount.ForeColor = CONST_TEXT_BLUE
   
   For i = 0 To mcArrayBookBank.ItemCount - 1
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_S Then
         cboBookBank.listindex = i - 1
         Exit For
      End If
   Next

   txtBFAmount.Text = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.USABLE_AMT)
   Call SetOptionByBookBank
   
'   If Not ListPVExpChequeD() Then
'      GoTo BEFORE_EXIT
'   End If
   
   
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPV_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetBookBank(pBookBankType As String)
   Dim i As Integer
   For i = 1 To mcArrayBookBank.ItemCount
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_TYPE) = pBookBankType Then
         cboBookBank.listindex = i - 1
         txtBFAmount.Text = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.USABLE_AMT)
         Exit For
      End If
   Next

End Sub

Private Sub SetBookBankByBookBankId(pBookBankId As String)
   Dim i As Integer
   For i = 1 To mcArrayBookBank.ItemCount
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_ID) = pBookBankId Then
         cboBookBank.listindex = i - 1
         txtBFAmount.Text = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.USABLE_AMT)
         Exit For
      End If
   Next

End Sub

Private Sub cmdRcpTf_Click()
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS306_6
   
   Set frm = New frmACCS306_6
   frm.Show vbModal
   
   If frm.SelectCancel Then
      If cboBookBank.Enabled = False And txtRcpTf.Text = "" Then
        cboBookBank.Enabled = True
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtRcpTf.Text = frm.rcpNO
   mRefRcpID = frm.RcpId
   mRefA2ChequeID = ""
   mRcpBookBankId = frm.BookBankId
   mRcpBookBankName = frm.BookBankName
   txtChequeAmount.Text = frm.RcpAmt
   txtChequeAmount.Enabled = False
   
   Call SetBookBank(frm.BookBankType)
   
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
   
   cboBookBank.Enabled = False
         
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRcpTf_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReceiveCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS306_3
   
   
   Set frm = New frmACCS306_3
   frm.P_RECEIVE_ID = mACCS384_ReceiveID
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then
        If cboBookBank.Enabled = False And txtReceiveCheque.Text <> "" Then
            cboBookBank.Enabled = True
        End If
      GoTo BEFORE_EXIT
   End If
   
   Dim wdDocNo As String
   txtReceiveCheque.Text = frm.P_CHEQUE_NO
   wdDocNo = frm.P_WD_DOC_NO
   lblDetail.Caption = "อ้างอิงเอกสารขอถอนคืนเลขที่: " & wdDocNo
   mACCS384_ReceiveID = frm.P_RECEIVE_ID
   txtChequeAmount.Text = frm.P_CHEQUE_AMT
   If Len(frm.P_BOOK_BANK_ID) > 0 Then
      mBookBankId = frm.P_BOOK_BANK_ID
      Call SetBookBankByBookBankId(mBookBankId)
      cboBookBank.Enabled = False
   Else
       cboBookBank.Enabled = True
   End If
   
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReceiveCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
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
   Call mLock.Init(Me)
   
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
   fraRefReqFlagNo.BackColor = &HFFFFFF
   fraChequeDetail.BackColor = &HFFFFFF
   fraCreateName.BackColor = &HFFFFFF
   fraRefReqFlagYes.BackColor = &HFFFFFF
'   lblDetail.Caption = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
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
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag)
   
   mMainMode = Add
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   mRefA2ChequeID = ""
   mRefChequeID = ""
   mRefRcpID = ""
   mPvEstimateFlag = ""
   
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

   mFlagClear = False
   
   mMainMode = edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mFlagClear = True
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS306s
   
   Set frm = New frmACCS306s
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   mChequeID = frm.P_CHEQUE_ID
   
   If Not GetCheque Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub frmPntDlg_onPrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
       Exit Sub
   End If
   
   Dim lngSin As Long
   Dim lngSout As Long

   'DO SOMETHING LIKE A BOSS
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_ID", mChequeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRINT_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_UpdPrintCheque", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   If Not GetCheque Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "frmPntDlg_onPrint")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS306_2
   
   Set frm = New frmACCS306_2
   frm.P_CHEQUE_ID = mChequeID
   frm.Show vbModal
   
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   'Set rpt = New clsPrintCheque
   Set rpt = New clsPrintCheque2
   Call rpt.AddParam(mChequeID, "CHEQUE_ID")
   Call rpt.AddParam("", "SAMPLE")
   
   If frm.Slash Then
      Call rpt.AddParam("YES", "SLASH")
   Else
      Call rpt.AddParam("NO", "SLASH")
   End If
   
   If frm.Header Then
      Call rpt.AddParam("YES", "HEADER")
   Else
      Call rpt.AddParam("NO", "HEADER")
   End If

   If frm.PrintWithStub Then
      Call rpt.AddParam("YES", "STUB")
   Else
      Call rpt.AddParam("NO", "STUB")
   End If
   
   Call rpt.AddParam(frm.PrinterSettingId, "PRINT_SETTING_ID")

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
   Set frmPntDlg = New frmPrintDialogWithEvent
   Set frmPreview.mSVSP.SetFormPrintDialog = frmPntDlg
   
   '#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
   '############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   
   If Not ValidateMainData Then
      GoTo BEFORE_EXIT
   End If
   
   If MsgBox("กรุณาตรวจสอบข้อมูลบัญชีธนาคาร, วันที่เช็ค, เลขที่เช็ค, สั่งจ่าย, จำนวนเงิน และชื่อผู้จัดทำให้ถูกต้องก่อนการบันทึก หากถูกต้องแล้วให้กดตกลง", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mMainMode
      Case Add
         If optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True And optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True Then
               If MsgBox(GetMsg(Confirmation, "ยกเลิกเช็คใบเดิม"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
                  GoTo BEFORE_EXIT
               End If
         End If
         
         If Not InsertCheque Then
            GoTo BEFORE_EXIT
         End If
         
      Case edit
         If Not UpdateCheque Then
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   If Not GetCheque Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mFlagACCS303 = False
   mFlagACCS384 = False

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
      Case edit
         If Not GetCheque Then
            GoTo BEFORE_EXIT
         End If
         
         mMainMode = Ready
         
   End Select
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mFlagACCS303 = False
   mFlagACCS384 = False
   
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
   
   Unload Me
   
   If mFlagRefresh Then
      Call frmACCS303.RefreshData
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReq_Click()
On Error GoTo ErrHandle
Dim i As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS302s
      
   Set frm = New frmACCS302s
   frm.P_REQ_TYPE = REQUEST_TYPE_2
   frm.P_STATUS = REQUEST_STATUS_Y
   frm.P_SRH_OPTION = SRH_OPTION_Q
   frm.Show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mcArrayBookBank.ItemCount
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_C Then
         cboBookBank.listindex = i - 1
         txtBFAmount.Text = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.USABLE_AMT)
         Exit For
      End If
   Next
   
   txtReqNo.Text = frm.gREQ_NO
   mReqId = frm.gREQ_ID
   mReqDate = ThaiDate(frm.gDOC_DATE)
   mPvType = frm.gPV_TYPE
   txtAvailableAmount.Text = frm.gREMAIN_AMT
   If mPvType = PV_TYPE_3 Then
      cmdReqDoc.Enabled = False
      txtChequeAmount.Enabled = True
      lblChequeAmount.ForeColor = CONST_TEXT_BLUE
      mReqPerID = frm.gREQ_PER_ID
'      If Len(cboPayee.Text) = 0 Then
'         cboPayee.Text = frm.gREQ_NAME
'      End If
    
        If Len(txtPayee.Text) = 0 Then
            txtPayee.Text = frm.gREQ_NAME
        End If
   Else
      cmdReqDoc.Enabled = True
      txtChequeAmount.Enabled = True
      txtChequeAmount.Enabled = True
      lblChequeAmount.ForeColor = CONST_TEXT_BLUE
'      txtChequeAmount.Enabled = False
'      lblChequeAmount.ForeColor = CONST_TEXT_BLACK
   End If
   
   cboBookBank.Enabled = False
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReqDoc_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmACCS306_1
   
   Set frm = New frmACCS306_1
   frm.P_REQ_ID = mReqId
   frm.P_REQ_NO = txtReqNo.Text
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
'   txtAvailableAmount.Text = frm.P_TOTAL_REQ_AMT
   mReqPerID = frm.P_REQ_PER_ID
   txtChequeAmount.Text = frm.P_SELECTED_REQ_AMT
   mEstimateTax = frm.P_REQUEST_OR_TAX
   mPvEstimateFlag = frm.P_PV_ESTIMATE_FLAG
   
   If mPvEstimateFlag = "Y" Then
        txtChequeAmount.Enabled = False
   Else
        txtChequeAmount.Enabled = True
   End If
   
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
   
'   If Len(cboPayee.Text) = 0 Then
'      cboPayee.Text = frm.P_REQ_NAME
'   End If
   
   If Len(txtPayee.Text) = 0 Then
      txtPayee.Text = frm.P_REQ_NAME
   End If
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdReqDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRefCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim calBalanceAmt As Double
   Dim frm As frmACCS306_4
   
   Set frm = New frmACCS306_4
   frm.P_REF_CHEQUE_FLAG = REF_CHEQUE_FLAG_1
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtRefCheque.Text = frm.P_CHEQUE_NO
   mRefChequeID = frm.P_CHEQUE_ID
   txtChequeAmount.Text = frm.P_CHEQUE_AMT
   mOldRefReqFlag = frm.P_REF_REQ_FLAG
   If Len(frm.P_BOOK_BANK_ID) > 0 Then
      mBookBankId = frm.P_BOOK_BANK_ID
      Call SetBookBankByBookBankId(mBookBankId)
      cboBookBank.Enabled = False
   Else
      cboBookBank.Enabled = True
   End If
   
'   If mOldRefReqFlag = "Y" Then
'      Call SetBookBank(BOOK_BANK_TYPE_C)
'   End If
   
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
   
'   If Len(cboPayee.Text) = 0 Then
'      cboPayee.Text = frm.P_PAYEE
'   End If
   
   calBalanceAmt = val(UnFormat_Number(txtBFAmount.Text))
   calBalanceAmt = calBalanceAmt + val(UnFormat_Number(txtChequeAmount.Text))
   txtBFAmount.Text = Format_Number(str(calBalanceAmt))
   
   If Len(txtPayee.Text) = 0 Then
      txtPayee.Text = frm.P_PAYEE
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRefCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRefA2Cheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS306_4
   
   Set frm = New frmACCS306_4
   frm.P_REF_CHEQUE_FLAG = REF_CHEQUE_FLAG_2
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtRefA2Cheque.Text = frm.P_CHEQUE_NO
   mRefA2ChequeID = frm.P_RV_CHEQUE_ID
   mRefRcpID = ""
   txtChequeAmount.Text = frm.P_CHEQUE_AMT
   mRcpBookBankId = frm.P_BOOK_BANK_ID

   If mRcpBookBankId <> "" Then
      Call SetBookBankByBookBankId(mRcpBookBankId)
   Else
      Call SetBookBank(BOOK_BANK_TYPE_C)
   End If
   
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
   
'   If Len(cboPayee.Text) = 0 Then
'      If Len(frm.P_PAYEE) > 0 Then
'         cboPayee.Text = frm.P_PAYEE
'      Else
'         cboPayee.Text = IIf(gUser.ORG_CENTER = "Y", "กระทรวงการคลัง", "สำนักงานคลังจังหวัด")
'      End If
'   End If
   
  If Len(txtPayee.Text) = 0 Then
      If Len(frm.P_PAYEE) > 0 Then
         txtPayee.Text = frm.P_PAYEE
      Else
         txtPayee.Text = IIf(gUser.ORG_CENTER = "Y", "กระทรวงการคลัง", "สำนักงานคลังจังหวัด")
      End If
   End If
   
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRefA2Cheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboBookBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mcArrayBookBank.ItemCount = 0 Then
      txtBFAmount.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtBFAmount.Text = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.USABLE_AMT)
   
   If mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_C Then
      If mFlagACCS384 = False Then
        optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True
        Call optRefReqFlag_Click(CA_REF_REQ_FLAG_YES)
      End If
   Else
      If mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_S Then
         optRefReqFlag(CA_REF_PV_FLAG_YES).value = True
         Call optRefReqFlag_Click(CA_REF_PV_FLAG_YES)
      Else
         optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True
         Call optRefReqFlag_Click(CA_REF_REQ_FLAG_NO)
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).value = True
         Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_0)
      End If
   End If

   Call SetOptionByBookBank
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBookBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetOptionByBookBank()
On Error GoTo ErrHandle
   If mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_C Then
      If mFlagACCS384 = False Then
            optRefReqFlag(CA_REF_REQ_FLAG_YES).Enabled = True
            optRefReqFlag(CA_REF_PV_FLAG_YES).Enabled = True
      End If
      
   ElseIf cboBookBank.Text = "" Then
        optRefReqFlag(CA_REF_REQ_FLAG_YES).Enabled = True
        optRefReqFlag(CA_REF_PV_FLAG_YES).Enabled = True
   Else
'      optRefReqFlag(CA_REF_REQ_FLAG_YES).Enabled = False
      If mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_S Then
         optRefReqFlag(CA_REF_PV_FLAG_YES).Enabled = True
      Else
         optRefReqFlag(CA_REF_PV_FLAG_YES).Enabled = False
      End If
'      optRefReqFlag(CA_REF_REQ_FLAG_YES).Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOptionByBookBank")
   Err.Raise gErrhandler.LastErrNo, "SetOptionByBookBank", gErrhandler.LastErrMsg
End Sub

Private Sub grdMergeCq_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim currRow As Long
Dim currCol As Long
Dim bEdit As Boolean

   bEdit = (mMainMode = Add)
   currRow = grdMergeCq.Row
   currCol = grdMergeCq.COL
   
   If currRow = 1 Then
      cmdMoveUp.Enabled = bEdit And False
   Else
      cmdMoveUp.Enabled = bEdit And True
   End If
   
   If currRow = grdMergeCq.ItemCount Then
      cmdMoveDown.Enabled = bEdit And False
   Else
      cmdMoveDown.Enabled = bEdit And True
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdMergeCq_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdPV_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   txtExpense.Text = mCArray(grdPV.Row, COL_OFFICER_PAYMENT.EXP_NAME)
   txtDebitAmt.Text = mCArray(grdPV.Row, COL_OFFICER_PAYMENT.DEBIT_AMT)
   txtAmount.Text = mCArray(grdPV.Row, COL_OFFICER_PAYMENT.PAY_AMT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdPV_RowColChange")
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
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID

BEFORE_EXIT:
   Set clsOrg = Nothing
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

Private Sub optRefChequeFlag_Click(Index As Integer)
On Error GoTo ErrHandle
   
   If mFlagClear Then
      Call ClearReqDetail
      Call ClearChequeDetail
      Call ClearReceiveChequeDetail
   End If
   
   Select Case Index
      ' จัดทำเช็คใบใหม่
      Case CA_REF_CHEQUE_FLAG_0
         lblRefCheque.ForeColor = CONST_TEXT_BLACK
         txtRefCheque.Enabled = False
         cmdRefCheque.Enabled = False
         
         lblRvCheque.ForeColor = CONST_TEXT_BLACK
         txtReceiveCheque.Enabled = False
         cmdReceiveCheque.Enabled = False
         
         lblRefA2Cheque.ForeColor = CONST_TEXT_BLACK
         txtRefA2Cheque.Text = ""
         txtRefA2Cheque.Enabled = False
         cmdRefA2Cheque.Enabled = False
         
         If gUser.ORG_CENTER = "Y" Then
            txtRcpTf.Text = ""
            txtRcpTf.Enabled = False
            cmdRcpTf.Enabled = False
         End If
         
         If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
            mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
         End If
         
         lblChequeAmount.ForeColor = CONST_TEXT_BLUE
         txtChequeAmount.Enabled = True
         cboBookBank.Enabled = True
      
      ' จัดทำเช็คทดแทนเช็คใบเดิม
      Case CA_REF_CHEQUE_FLAG_1
         lblRefCheque.ForeColor = CONST_TEXT_BLUE
         txtRefCheque.Enabled = True
         cmdRefCheque.Enabled = True
         
         lblRvCheque.ForeColor = CONST_TEXT_BLACK
         txtReceiveCheque.Enabled = False
         cmdReceiveCheque.Enabled = False
         
         lblRefA2Cheque.ForeColor = CONST_TEXT_BLACK
         txtRefA2Cheque.Text = ""
         txtRefA2Cheque.Enabled = False
         cmdRefA2Cheque.Enabled = False
         
         If gUser.ORG_CENTER = "Y" Then
            txtRcpTf.Text = ""
            txtRcpTf.Enabled = False
            cmdRcpTf.Enabled = False
         End If
         
         lblChequeAmount.ForeColor = CONST_TEXT_BLACK
         txtChequeAmount.Enabled = False
      
      ' เช็คจากระบบรายได้ที่ต้องการเปลี่ยนชื่อสั่งจ่าย
      Case CA_REF_CHEQUE_FLAG_2
         lblRefCheque.ForeColor = CONST_TEXT_BLACK
         txtRefCheque.Enabled = False
         cmdRefCheque.Enabled = False
         
         lblRvCheque.ForeColor = CONST_TEXT_BLACK
         txtReceiveCheque.Enabled = False
         cmdReceiveCheque.Enabled = False
         
         If gUser.ORG_CENTER = "N" Then
            lblRefA2Cheque.ForeColor = CONST_TEXT_BLUE
         Else
            lblRefA2Cheque.ForeColor = CONST_TEXT_BLACK
            txtRcpTf.Enabled = True
            cmdRcpTf.Enabled = True
         End If
         txtRefA2Cheque.Enabled = True
         cmdRefA2Cheque.Enabled = True
         
         lblChequeAmount.ForeColor = CONST_TEXT_BLACK
         txtChequeAmount.Enabled = False
         
'         If gUser.ORG_CENTER = "Y" Then
'            cboPayee.Text = "กระทรวงการคลัง"
'         Else
'            cboPayee.Text = "สำนักงานคลังจังหวัด"
'         End If
         
         If gUser.ORG_CENTER = "Y" Then
            txtPayee.Text = "กระทรวงการคลัง"
         Else
            txtPayee.Text = "สำนักงานคลังจังหวัด"
         End If
      
            ' จัดทำเช็คเพื่อจ่ายผู้ขอถอนคืนเงิน
      Case CA_REF_CHEQUE_FLAG_3
         lblRvCheque.ForeColor = CONST_TEXT_BLUE
         txtReceiveCheque.Enabled = True
         cmdReceiveCheque.Enabled = True
         
         lblRefCheque.ForeColor = CONST_TEXT_BLACK
         txtRefCheque.Enabled = False
         cmdRefCheque.Enabled = False
                 
         lblRefA2Cheque.ForeColor = CONST_TEXT_BLACK
         txtRefA2Cheque.Text = ""
         txtRefA2Cheque.Enabled = False
         cmdRefA2Cheque.Enabled = False
         
         If gUser.ORG_CENTER = "Y" Then
            txtRcpTf.Text = ""
            txtRcpTf.Enabled = False
            cmdRcpTf.Enabled = False
         End If
         
         lblChequeAmount.ForeColor = CONST_TEXT_BLACK
         txtChequeAmount.Enabled = False
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRefChequeFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRefReqFlag_Click(Index As Integer)
On Error GoTo ErrHandle
   
   If mFlagClear Then
      Call ClearReqDetail
      Call ClearChequeDetail
      Call ClearReceiveChequeDetail
      cboBookBank.Enabled = True
   End If
   
   Select Case Index
      ' อ้างอิงฎีกา
      Case CA_REF_REQ_FLAG_YES
         fraRefReqFlagYes.Visible = True
         fraRefReqFlagNo.Visible = False
         
         'อ้างอิงเช็คค่าจ้าง
         fraChkMerge.Visible = False
         fraRefPV.Visible = False
         fraMrege.Visible = False
         
         fraChkMerge.BackColor = &HFFFFFF
         fraRefPV.BackColor = &HFFFFFF
         fraMrege.BackColor = &HFFFFFF
         
         fraChequeDetail.Top = CONST_FIX_POS_CHEQUE_DETAIL_YES
         fraCreateName.Top = CONST_FIX_POS_CHEQUE_DETAIL_YES + fraChequeDetail.Height
         
         lblChequeAmount.ForeColor = CONST_TEXT_BLACK
         If mPvType = PV_TYPE_3 Then
            txtChequeAmount.Enabled = True
'         Else
'            txtChequeAmount.Enabled = False
         End If
         
      ' อ้างอิงใบสำคัญจ่ายค่าจ้าง
      Case CA_REF_PV_FLAG_YES
         fraRefReqFlagYes.Visible = False
         fraRefReqFlagNo.Visible = False
         
         'รวมเช็คค่าจ้าง
         If gUser.ORG_CENTER = "Y" Then
            fraChkMerge.Visible = True
            chkMerge.Enabled = True
            
            If mMergeFlag = "Y" Then
               chkMerge.value = CHECKED
               fraMrege.Visible = True
               fraRefPV.Visible = False
               fraChequeDetail.Top = 3570
               fraCreateName.Top = 3570 + fraChequeDetail.Height
            Else
               chkMerge.value = Unchecked
               fraMrege.Visible = False
               fraRefPV.Visible = True
               fraRefPV.Top = 1860
               fraChequeDetail.Top = 2310
               fraCreateName.Top = 2310 + fraChequeDetail.Height
            End If

            txtChequeAmount.Enabled = True
            lblChequeAmount.ForeColor = &HFF0000
            
'            fraChequeDetail.Top = 2250
'            fraCreateName.Top = 2250 + fraChequeDetail.Height 'CONST_FIX_POS_CHEQUE_DETAIL_YES + fraChequeDetail.Height
         Else
            fraChkMerge.Visible = False
            fraRefPV.Visible = True
            fraMrege.Visible = False
            chkMerge.Enabled = False
'            If mMergeFlag = "Y" Then
'               chkMerge.value = Checked
'               fraMrege.Visible = True
'            Else
'               chkMerge.value = Unchecked
'               fraMrege.Visible = False
'            End If
            
            fraRefPV.Top = 1500
            fraChequeDetail.Top = 1890
            fraCreateName.Top = 1890 + fraChequeDetail.Height 'CONST_FIX_POS_CHEQUE_DETAIL_YES + fraChequeDetail.Height
         End If
         
         fraChkMerge.BackColor = &HFFFFFF
         fraRefPV.BackColor = &HFFFFFF
         fraMrege.BackColor = &HFFFFFF
         
         fraPVDetail.Visible = True
         cmdEditDetail.Enabled = False
         cmdDelete.Enabled = False
         cmdPV.Enabled = True
         
         
         
      ' ไม่อ้างอิงฎีกา
      Case CA_REF_REQ_FLAG_NO
         fraRefReqFlagYes.Visible = False
         fraRefReqFlagNo.Visible = True
         
         'รวมเช็คค่าจ้าง
         fraChkMerge.Visible = False
         fraRefPV.Visible = False
         fraMrege.Visible = False

         fraChkMerge.BackColor = &HFFFFFF
         fraRefPV.BackColor = &HFFFFFF
         fraMrege.BackColor = &HFFFFFF
         
         fraChequeDetail.Top = 3000
         fraCreateName.Top = 3000 + fraChequeDetail.Height
         If gUser.ORG_CENTER = "Y" Then
            optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).value = True
            labRcp.Visible = True
            txtRcpTf.Visible = True
            cmdRcpTf.Visible = True
            Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_0)
            cboBookBank.Enabled = True
         Else
            If mFlagACCS384 = True Then
                optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).value = True
                Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_3)
            Else
                optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True
                Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_1)
            End If
                
            labRcp.Visible = False
            txtRcpTf.Visible = False
            cmdRcpTf.Visible = False
            
         End If
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRefReqFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAvailableAmount_Change()
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAvailableAmount_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBFAmount_Change()
On Error GoTo ErrHandle
   
   Call CalculateBalance
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBFAmount_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeAmount_Change()
On Error GoTo ErrHandle
   
   Call CalculateBalance
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmount_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPVNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim TotalDocAmt As Double
   Dim totalPaidAmt As Double
   
   
   'Validate
   If Not AccValidate_Lengh(txtPVNo.Text, lblPVNo.Caption, 1, 20, True) Then
      mLock.UnlockUI
      If txtPVNo.Enabled Then txtPVNo.SetFocus
      GoTo BEFORE_EXIT
   End If
  
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrgCode.tag) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_FROM", txtPVNo.Text) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_TO", txtPVNo.Text) Then: GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_SrhPVForCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
  
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, 8, rcode) Then GoTo BEFORE_EXIT
      
   'ReDim pData(COL.count - 1) As String
   
   Call cls.SetValue(0, "PV_ID")
   mPVId = cls.GetValue(0)
   
   Call cls.SetValue(1, "BOOK_BANK_ID")
   mBookBankId = cls.GetValue(1)
   For i = 1 To mcArrayBookBank.ItemCount
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_ID) = mBookBankId Then
         cboBookBank.listindex = i
         Exit For
      End If
   Next

   
   Call cls.SetValue(2, "TOTAL_DOC_AMT")
   TotalDocAmt = ToDbl(cls.GetValue(2))
   
   Call cls.SetValue(3, "TOTAL_PAID_AMT")
   totalPaidAmt = ToDbl(cls.GetValue(3))
   
   txtPVRemainAmt.Text = Format_Money(TotalDocAmt - totalPaidAmt)
   
   If Not ListPVExpChequeD() Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPVNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpTf_Change()
On Error GoTo ErrHandle
   
   mRefA2ChequeID = ""
   txtPayee.Text = ""
   txtChequeAmount.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpTf_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpTf_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRcpTf)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpTf_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpTf_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtRcpTf.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, labRcp.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRcpTf.Enabled Then
         txtRcpTf.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchReceipt Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpTf_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtReceiveCheque_Change()
On Error GoTo ErrHandle
   
   mACCS384_ReceiveID = ""
   lblDetail.Caption = ""
   txtChequeAmount.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReceiveCheque_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReceiveCheque_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtReceiveCheque.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblRvCheque.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtReceiveCheque.Enabled Then
         txtReceiveCheque.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchReceiveCheque Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReceiveCheque_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefA2Cheque_Change()
On Error GoTo ErrHandle
   
   mRefA2ChequeID = ""
   txtPayee.Text = ""
   txtChequeAmount.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefA2Cheque_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefA2Cheque_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtRefA2Cheque.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblRefA2Cheque.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRefA2Cheque.Enabled Then
         txtRefA2Cheque.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchChequeEx Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefA2Cheque_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefCheque_Change()
On Error GoTo ErrHandle
   
   mRefChequeID = ""
'   cboPayee.Text = ""
   txtPayee.Text = ""
   txtChequeAmount.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefCheque_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefCheque_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtRefCheque.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblRefCheque.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtRefCheque.Enabled Then
         txtRefCheque.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchChequeEx Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefCheque_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle
   
   mReqId = ""
   mReqPerID = ""
   mPvType = ""
   txtAvailableAmount.Text = ""
   txtChequeAmount.Text = ""
   
   cmdReqDoc.Enabled = False
   txtChequeAmount.Enabled = False
   lblChequeAmount.ForeColor = CONST_TEXT_BLACK
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtReqNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Call GetRequest
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetRequest()
On Error GoTo ErrHandle
Dim i As Integer

   If Len(txtReqNo.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblReqNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtReqNo.Enabled Then
         txtReqNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To mcArrayBookBank.ItemCount
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_TYPE) = BOOK_BANK_TYPE_C Then
         cboBookBank.listindex = i - 1
         txtBFAmount.Text = mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.USABLE_AMT)
         Exit For
      End If
   Next
   
   If Not ListRequest Then
      GoTo BEFORE_EXIT
   End If
   
   If mPvType = PV_TYPE_3 Then
      cmdReqDoc.Enabled = False
      txtChequeAmount.Enabled = True
      lblChequeAmount.ForeColor = CONST_TEXT_BLUE
   Else
      cmdReqDoc.Enabled = True
      txtChequeAmount.Enabled = True
      lblChequeAmount.ForeColor = CONST_TEXT_BLUE
'      txtChequeAmount.Enabled = False
'      lblChequeAmount.ForeColor = CONST_TEXT_BLACK
   End If

   If mFlagACCS303 = True Then
        cboBookBank.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetRequest")
   Err.Raise gErrhandler.LastErrNo, "GetRequest", gErrhandler.LastErrMsg
End Sub

Private Sub txtRefCheque_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRefCheque)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefCheque_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefA2Cheque_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRefA2Cheque)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefA2Cheque_GotFocus")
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

Private Sub txtChequeNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtChequeNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   Call InitForm_Style(Me)
   
   mFlagClear = True
   Set mcArrayBookBank = New CgrdArray
   mcArrayBookBank.Init (COL_BOOK_BANK.count)
   
   optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True
   Call optRefReqFlag_Click(CA_REF_REQ_FLAG_YES)
   initGrid
   
   If (mFlagACCS303 = False And mFlagACCS384 = False) Then
      mMainMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
'      initGrid
   Else
      Call cmdAdd_Click
      
      mMainMode = Add
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      
      If mFlagACCS303 = True Then
            txtReqNo.Text = mACCS303_ReqNo
            mReqId = mACCS303_ReqID
            mReqPerID = mACCS303_ReqPerID
            mPvType = mACCS303_PvType
            If mPvType = PV_TYPE_3 Then
               cmdReqDoc.Enabled = False
            Else
               cmdReqDoc.Enabled = True
            End If
            mFlagRefresh = True
            Call GetRequest
      
      ElseIf mFlagACCS384 = True Then
'        optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True
'        optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).value = True
        Call SearchReceiveCheque
      End If
      
      SendKeys "{TAB}"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

Dim mq_ColCount As Long
Dim mq_GXColumns() As GXColumn
Dim mq_TotalWidth As Long
Set mqCGridEx = New CGridEX
Set mqCArray = New CgrdArray

   m_TotalWidth = 10
   Call Grid_Init_Default(grdPV, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าใช้จ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหลือจ่าย", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่าย", 2, jgexAlignLeft)
   Call CrateGrid(grdPV, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(4)
   Call mCGridEX.InitObject(grdPV, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   'grid รวมเช็คค่าจ้าง
   mq_TotalWidth = 18
   Call Grid_Init_Default(grdMergeCq, False, True, True)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเช็ค", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "ลำดับการตัดจ่าย", 2, jgexAlignCenter)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 2, jgexAlignCenter)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 2, jgexAlignCenter)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "อ้างอิงฏีกาเลขที่", 2, jgexAlignCenter)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "หักเงินที่ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "จำนวนเงินตามเช็ค", 3, jgexAlignRight)
   Call AddGridColumn(mq_GXColumns, mq_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงเหลือที่จ่ายได้", 4, jgexAlignRight)
   Call CrateGrid(grdMergeCq, mq_GXColumns, mq_TotalWidth, 300)
   Call mqCArray.Init(COL_REF_CQ.REF_COUNT)
   Call mqCGridEx.InitObject(grdMergeCq, mqCArray, , False)
   
   mqCGridEx.AutoSortColumn = False
   mqCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   cboBookBank.tabIndex = Index
   Index = Index + 1
   optRefReqFlag(CA_REF_REQ_FLAG_YES).tabIndex = Index
   Index = Index + 1
   optRefReqFlag(CA_REF_PV_FLAG_YES).tabIndex = Index
   Index = Index + 1
   optRefReqFlag(CA_REF_REQ_FLAG_NO).tabIndex = Index
   Index = Index + 1
   txtReqNo.tabIndex = Index
   Index = Index + 1
   cmdReq.tabIndex = Index
   Index = Index + 1
   cmdReqDoc.tabIndex = Index
   Index = Index + 1
   optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).tabIndex = Index
   Index = Index + 1
   optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).tabIndex = Index
   Index = Index + 1
   txtRefCheque.tabIndex = Index
   Index = Index + 1
   cmdRefCheque.tabIndex = Index
   Index = Index + 1
   optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).tabIndex = Index
   Index = Index + 1
   txtRefA2Cheque.tabIndex = Index
   Index = Index + 1
   cmdRefA2Cheque.tabIndex = Index
   Index = Index + 1
   mskDate(CA_CHEQUE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_CHEQUE_DATE).tabIndex = Index
   Index = Index + 1
   txtChequeNo.tabIndex = Index
   Index = Index + 1
'   cboPayee.TabIndex = index
'   index = index + 1
   txtPayee.tabIndex = Index
   Index = Index + 1
   txtChequeAmount.tabIndex = Index
   Index = Index + 1
   cboCreateName.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Call ResetControlProperty(Me)
   
   cmdDate(CA_CHEQUE_DATE).Picture = LoadResPicture("CALENDAR", 0)
   
'   cboPayee.Clone = gCboOfficer
'   cboPayee.LockLevel = cbsOffice
'
'   Call LstChequePayeeComboSelect(cboPayee, gUser.ORG_ID)
'   cboPayee.LockLevel = cbsOffice
   
   cboCreateName.Clone = gCboOfficer
   cboCreateName.LockLevel = cbsOffice
   
   
   txtReqNo.maxLength = 20
   txtRefCheque.maxLength = 8
   txtRefA2Cheque.maxLength = 8
   txtChequeNo.maxLength = 8
   
   txtChequeNo.InputStyle = eNumberOnly
   
   txtAvailableAmount.alignment = vbRightJustify
   txtBFAmount.alignment = vbRightJustify
   txtCFAmount.alignment = vbRightJustify
   
   txtChequeAmount.InputStyle = eCurrency
   txtChequeAmount.alignment = vbRightJustify
   txtChequeAmount.MaxValue = 9999999999999.99
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   mcArrayBookBank.Clear
   mChequeID = ""
   mPvEstimateFlag = ""
   mIsChequePay = False
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
         obj.tag = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
         obj.tag = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      ElseIf TypeOf obj Is ComboSelect Then
         obj.listindex = -1
      ElseIf TypeOf obj Is OptionButton Then
         obj.value = False
      End If
   Next
   lblChequeStatus.Caption = "สถานะ : "
   chkMerge.value = Unchecked
   mqCArray.Clear
   mqCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearReqDetail()
On Error GoTo ErrHandle
   
   If Not mFlagACCS303 Then
      txtReqNo.Text = ""
      mReqId = ""
      mPvType = ""
   End If
   
   txtPVNo.Text = ""
   txtPVRemainAmt.Text = ""
   
   'mReqPerID = ""
   txtAvailableAmount.Text = ""
   
   txtRefCheque.Text = ""
   mRefChequeID = ""
   txtRefA2Cheque.Text = ""
   mRefA2ChequeID = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearReqDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearReqDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearChequeDetail()
On Error GoTo ErrHandle
   
   mskDate(CA_CHEQUE_DATE).Text = gConstMskDate
   txtChequeNo.Text = ""
   txtPayee.Text = ""
'   txtBFAmount.Text = ""
   txtChequeAmount.Text = ""
   txtCFAmount.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearChequeDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearChequeDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearReceiveChequeDetail()
On Error GoTo ErrHandle
   
   mskDate(CA_CHEQUE_DATE).Text = gConstMskDate
   txtReceiveCheque.Text = ""
   lblDetail.Caption = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearReceiveChequeDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearReceiveChequeDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
                  obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
      
         optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True
         Call optRefReqFlag_Click(CA_REF_REQ_FLAG_YES)
         
         mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName.Text = gUser.ORG_NAME
         mskOrgCode.tag = gUser.ORG_ID
         fraPVDetail.Visible = False
         grdMergeCq.Enabled = False
         
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag) And Not mChequeStatusCancel
         
         If Not mIsChequePay Then
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
         Else
            cmdDetail.Visible = True
            cmdDetail.Enabled = True
         End If
         
         If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
            If mskOrgCode.tag = gUser.ORG_ID Then
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            Else
               cmdEdit.Enabled = False
               If mStatus = "N" Then
                    cmdDelete.Enabled = True
               Else
                    cmdDelete.Enabled = False
               End If
            End If
         Else
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            If mStatus = "Y" Then
                cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            Else
                cmdDelete.Enabled = False
            End If
         End If
         
         If mCashedFlag Or mChequeStatusCancel Or mPrintFlag Then
            cmdEdit.Enabled = False
         End If
         
         If mCashedFlag Then
              cmdDelete.Enabled = False
         End If
         ' ต้อง check เพิ่มว่าเป็น PV ที่มีรายละเอียดหรือไม่
         fraPVDetail.Visible = False
         grdMergeCq.Enabled = True
         
      ' ADD
      Case Add
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         cboBookBank.Enabled = True
        optRefReqFlag(CA_REF_REQ_FLAG_YES).Enabled = True
        If mFlagACCS384 = True Then
            optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True
        Else
            optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True
        End If
        cmdDetail.Visible = False
        cmdDetail.Enabled = False
        
        optRefReqFlag(CA_REF_REQ_FLAG_NO).Enabled = True
        optRefReqFlag(CA_REF_PV_FLAG_YES).Enabled = True
        txtReqNo.Enabled = True
        cmdReq.Enabled = True
        cmdReqDoc.Enabled = False
        If gUser.ORG_CENTER = "N" Then
           optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).Enabled = False
        Else
           optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).Enabled = True
        End If
                                 
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).Enabled = True
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).Enabled = True
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).Enabled = True
         mskDate(CA_CHEQUE_DATE).Enabled = True
         cmdDate(CA_CHEQUE_DATE).Enabled = True
         txtChequeNo.Enabled = True
         txtPayee.Enabled = True
         cmdPayee.Enabled = True
         txtChequeAmount.Enabled = True
                 
        If mFlagACCS384 = True Then
            Call optRefReqFlag_Click(CA_REF_REQ_FLAG_NO)
        Else
            Call optRefReqFlag_Click(CA_REF_REQ_FLAG_YES)
        End If
         
         cboCreateName.Enabled = True
         
         If gUser.ORG_CENTER = "N" Then
            cboBookBank.Enabled = False
         Else
            cboBookBank.Enabled = True
         End If
         
         mLock.UnlockUI
         If cboBookBank.Enabled And cboBookBank.Visible Then
            cboBookBank.SetFocus
         End If
         
         grdMergeCq.Enabled = True
      
      ' EDIT
      Case edit
'         Call cboBookBank_Click
         
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False
         cboBookBank.Enabled = False
         optRefReqFlag(CA_REF_REQ_FLAG_YES).Enabled = False
         optRefReqFlag(CA_REF_REQ_FLAG_NO).Enabled = False
         optRefReqFlag(CA_REF_PV_FLAG_YES).Enabled = False
         txtReqNo.Enabled = True
         cmdReq.Enabled = True
         cmdReqDoc.Enabled = False
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).Enabled = False
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).Enabled = False
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).Enabled = False
         optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).Enabled = False
         mskDate(CA_CHEQUE_DATE).Enabled = True
         cmdDate(CA_CHEQUE_DATE).Enabled = True
         txtChequeNo.Enabled = True
         txtPayee.Enabled = True
         cmdPayee.Enabled = True
         cboCreateName.Enabled = True
         If mPvEstimateFlag = "Y" Then
            txtChequeAmount.Enabled = False
         Else
             txtChequeAmount.Enabled = True
         End If
         
         
         If optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True Then
            txtReqNo.Enabled = False
            cmdReq.Enabled = False
            cmdReqDoc.Enabled = False
'            txtChequeAmount.Enabled = IIf(mPvType = PV_TYPE_3, True, False)
            
         ElseIf optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True Then
            If optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).value = True Then
               Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_0)
            ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True Then
               Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_1)
            ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then
               Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_2)
            ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).value = True Then
               Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_3)
            End If
         
         Else 'อ้างอิงเช็คค่าจ้าง
            If mMergeFlag = "Y" And mMainMode = edit Then
               cmdAddCheque.Enabled = False
               cmdDelCheque.Enabled = False
            End If
         End If
         
         mLock.UnlockUI
         If mskDate(CA_CHEQUE_DATE).Enabled Then
            mskDate(CA_CHEQUE_DATE).SetFocus
         End If
        grdMergeCq.Enabled = True
        
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim bCutChequeSelected As Boolean

   ValidateMainData = False
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) = 0 Then
      MsgBox GetMsg(Require_Data_Combo, lblBookBank.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboBookBank.Enabled Then
         cboBookBank.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'อ้างอิงฎีกา
   If optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True Then
      If Len(txtReqNo.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, lblReqNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtReqNo.Enabled Then
            txtReqNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(mReqId) = 0 Then
         If Not ListRequest Then
            GoTo BEFORE_EXIT
         End If
      End If
      
      If mPvType <> PV_TYPE_3 Then
         If Len(mReqPerID) = 0 Then
            MsgBox GetMsg(Reguire_optionButton, "รายละเอียดฎีกา"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cmdReqDoc.Enabled Then
               cmdReqDoc.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
   'ไม่อ้างอิงฎีกา
   ElseIf optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True Then
      If optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).value = True Then
         'Do Nothing
         
      ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True Then 'เช็คใบใหม่อ้างอิงใบเดิม
         If Len(txtRefCheque.Text) = 0 Then
            MsgBox GetMsg(Missing_Data, lblRefCheque.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRefCheque.Enabled Then
               txtRefCheque.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf Len(mRefChequeID) = 0 Then
            If Not SearchChequeEx Then
               GoTo BEFORE_EXIT
            End If
         End If
         
      ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then 'เช็คที่อ้างอิงเช็ค/เงินโอนจากระบบรายได้
         If Len(txtRefA2Cheque.Text) = 0 And gUser.ORG_CENTER = "N" Then
               MsgBox GetMsg(Missing_Data, lblRefA2Cheque.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If txtRefA2Cheque.Enabled Then
                  txtRefA2Cheque.SetFocus
               End If
               GoTo BEFORE_EXIT
         ElseIf Len(txtRefA2Cheque.Text) = 0 And Len(txtRcpTf.Text) = 0 And gUser.ORG_CENTER = "Y" Then
               MsgBox GetMsg(Missing_Data, lblRefA2Cheque.Caption & " หรือ" & labRcp.Caption & "อย่างใดอย่างหนึ่ง"), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If txtRefA2Cheque.Enabled Then
                  txtRefA2Cheque.SetFocus
               End If
               GoTo BEFORE_EXIT
         ElseIf Len(txtRefA2Cheque.Text) <> 0 And Len(txtRcpTf.Text) <> 0 And gUser.ORG_CENTER = "Y" Then
               MsgBox GetMsg(Missing_Data, lblRefA2Cheque.Caption & " หรือ" & labRcp.Caption & "แค่อย่างใดอย่างหนึ่งเท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If txtRefA2Cheque.Enabled Then
                  txtRefA2Cheque.SetFocus
               End If
               GoTo BEFORE_EXIT
         End If
         'กรณีที่อ้างอิงใบเสร็จเงินโอน ชื่อสมุดบัญชีต้องตรงกับในใบเสร็จ
         If Trim(txtRcpTf.Text) <> "" Then
            If mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID) <> mRcpBookBankId Then
               MsgBox GetMsg(Invalid_Data, "บัญชีธนาคารต้องเป็นบัญชีเดียวกันกับที่มีการรับเงินโอน (บัญชีที่รับเงินโอนคือ " & mRcpBookBankName & ")"), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboBookBank.Enabled Then
                  cboBookBank.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      End If
      
   ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).value = True Then 'อ้างอิงเช็คเงินคืน
        If Len(txtReceiveCheque.Text) = 0 Then
                MsgBox GetMsg(Missing_Data, lblRvCheque.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
                mLock.UnlockUI
                If txtReceiveCheque.Enabled Then
                   txtReceiveCheque.SetFocus
                End If
                GoTo BEFORE_EXIT
        End If
   End If
   
   If Not AccValidate_Date(mskDate(CA_CHEQUE_DATE).Text, lblDate(CA_CHEQUE_DATE).Caption, True, True) Then
         mLock.UnlockUI
         If mskDate(CA_CHEQUE_DATE).Enabled Then
            mskDate(CA_CHEQUE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
'   If optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True Then
'      If Not AccValidate_Date_Compare(mskDate(CA_CHEQUE_DATE).Text, mReqDate, "วันที่เช็ค", "วันที่ฎีกา", DATECMP_LESSER, " (" & mReqDate & ")") Then
'         mLock.UnlockUI
'         If mskDate(CA_CHEQUE_DATE).Enabled Then
'            mskDate(CA_CHEQUE_DATE).SetFocus
'         End If
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not AccValidate_Lengh(txtChequeNo.Text, "เลขที่เช็ค", 7, 8, True, True) Then
      mLock.UnlockUI
      If txtChequeNo.Enabled Then
         txtChequeNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtChequeNo.Text, "เลขที่เช็ค", True, True) Then
      mLock.UnlockUI
      If txtChequeNo.Enabled Then
         txtChequeNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Len(cboPayee.Text) = 0 Then
'      MsgBox GetMsg(Missing_Data, lblPayee.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      If cboPayee.Enabled Then
'         cboPayee.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Len(txtPayee.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblPayee.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtPayee.Enabled Then
         txtPayee.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtChequeAmount.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblChequeAmount.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtChequeAmount.Enabled Then
         txtChequeAmount.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf val(Unformat_Money(txtChequeAmount.Text)) <= 0 Then
      MsgBox GetMsg(Invalid_Data, lblChequeAmount.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtChequeAmount.Enabled Then
         txtChequeAmount.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True Then
      If val(Unformat_Money(txtChequeAmount.Text)) > val(Unformat_Money(txtAvailableAmount.Text)) + IIf(mMainMode = edit, mChequeAmt, 0) Then
         MsgBox "จำนวนเงินที่ระบุมีค่ามากกว่าจำนวนเงินคงเหลือของฎีกานี้", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtChequeAmount.Enabled Then
            txtChequeAmount.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf optRefReqFlag(CA_REF_PV_FLAG_YES).value = True And mMergeFlag = "N" Then
      If val(Unformat_Money(txtChequeAmount.Text)) > val(Unformat_Money(txtPVRemainAmt.Text)) + IIf(mMainMode = edit, mChequeAmt, 0) Then
         MsgBox "จำนวนเงินที่ระบุมีค่ามากกว่าจำนวนเงินคงเหลือของเช็คค่าจ้าง", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtChequeAmount.Enabled Then
            txtChequeAmount.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf optRefReqFlag(CA_REF_PV_FLAG_YES).value = True And chkMerge.value = CHECKED Then
      If mqCArray.ItemCount <= 0 Then
         MsgBox "กรุณาระบุข้อมูล " & fraMrege.Caption & " อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cmdAddCheque.Enabled And cmdAddCheque.Visible Then
            cmdAddCheque.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(cboCreateName.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblCreateName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboCreateName.Enabled Then
         cboCreateName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   Dim clsV As clsValidateCboOfficer
   Set clsV = New clsValidateCboOfficer
   Call clsV.AddCombo(cboCreateName)
   If Not clsV.Validate Then
      GoTo BEFORE_EXIT
   End If

   If val(Unformat_Money(txtBFAmount.Text)) < val(Unformat_Money(txtChequeAmount.Text)) Then
         MsgBox "จำนวนเงินที่ระบุมีค่ามากกว่าจำนวนเงินคงเหลือในบัญชีธนาคาร โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtChequeAmount.Enabled Then
            txtChequeAmount.SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub CalculateBalance()
On Error GoTo ErrHandle
   
   If Len(txtBFAmount.Text) = 0 Or Len(txtChequeAmount.Text) = 0 Then
      txtCFAmount.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(UnFormat_Number(txtBFAmount.Text)) Or Not IsNumeric(UnFormat_Number(txtChequeAmount.Text)) Then
      txtCFAmount.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtCFAmount.Text = Format_Number(CDbl(UnFormat_Number(txtBFAmount.Text)) - (CDbl(UnFormat_Number(txtChequeAmount.Text))))

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateBalance")
   Err.Raise gErrhandler.LastErrNo, "CalculateBalance", gErrhandler.LastErrMsg
End Sub

Private Function ListRequest() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim cls As clsPipeData

   ListRequest = False
   
   strServiceName = "A3_LstRequest"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_REQ_NO", txtReqNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REQ_TYPE", REQUEST_TYPE_2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", REQUEST_STATUS_Y) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SRH_OPTION", SRH_OPTION_Q) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True, "เลขที่ฎีกา") Then GoTo BEFORE_EXIT
   
   mReqId = Replace(SASDGetValue(gSaSc, lngSout, "REQ_ID"), "|", "")
   mReqDate = ThaiDate(Replace(SASDGetValue(gSaSc, lngSout, "REQ_DATE"), "|", ""))
   mPvType = Replace(SASDGetValue(gSaSc, lngSout, "PV_TYPE"), "|", "")
   
   txtAvailableAmount.Text = Format_Number(GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REMAIN_AMT")))
   
'   If mPvType = PV_TYPE_3 Then
'      mReqPerID = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REQ_PER_ID"))
'      If Len(cboPayee.Text) = 0 Then
'         cboPayee.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REQ_NAME"))
'      End If
'   End If
   
   If mPvType = PV_TYPE_3 Then
      mReqPerID = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REQ_PER_ID"))
      If Len(txtPayee.Text) = 0 Then
         txtPayee.Text = GetDataSinglePipe(SASDGetValue(gSaSc, lngSout, "REQ_NAME"))
      End If
   End If
   
   ListRequest = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRequest")
   Err.Raise gErrhandler.LastErrNo, "ListRequest", gErrhandler.LastErrMsg
End Function

Private Function GetCheque() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strServiceName As String
   Dim payDate As String
   Dim strRetMsg As String
   Dim cls As clsPipeData
   Dim RowCount As Long
   Dim pData() As String
   Dim i As Integer

   GetCheque = False
   
   strServiceName = "A3_GetCheque"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_ID", mChequeID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   mskOrgCode.Text = Format_Org(SASDGetValue(gSaSc, lngSout, "ORG_FULLCODE"))
   txtOrgName.Text = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   mskOrgCode.tag = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mRcpBookBankId = SASDGetValue(gSaSc, lngSout, "BOOK_BANK_ID")
   payDate = SASDGetValue(gSaSc, lngSout, "PAY_DATE")
   mPvEstimateFlag = SASDGetValue(gSaSc, lngSout, "PV_ESTIMATE_FLAG")
   
   If payDate <> "" Then
        mIsChequePay = True
   Else
        mIsChequePay = False
   End If
   
   Call LoadCboBookBank(cboBookBank, mcArrayBookBank, "", mskOrgCode.tag)
   
   For i = 1 To mcArrayBookBank.ItemCount
      If mcArrayBookBank(i, COL_BOOK_BANK.BOOK_BANK_ID) = mRcpBookBankId Then 'SASDGetValue(gSaSc, lngSout, "BOOK_BANK_ID") Then
         cboBookBank.listindex = i - 1
         Call cboBookBank_Click
         Exit For
      End If
   Next i
   
   mRefReqFlag = SASDGetValue(gSaSc, lngSout, "REF_REQ_FLAG")
   mMergeFlag = SASDGetValue(gSaSc, lngSout, "MERGE_FLAG")
   
   Select Case mRefReqFlag
      Case REF_REQUEST_FLAG_Y           'อ้างอิงฏีกา
            optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True
            Call optRefReqFlag_Click(CA_REF_REQ_FLAG_YES)
            
            txtReqNo.Text = SASDGetValue(gSaSc, lngSout, "REQ_NO")
            mReqId = SASDGetValue(gSaSc, lngSout, "REQ_ID")
            mReqPerID = SASDGetValue(gSaSc, lngSout, "REQ_PER_ID")
            txtAvailableAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "AVAILABLE_AMT"))
            mPvType = SASDGetValue(gSaSc, lngSout, "PV_TYPE")
         
      Case REF_REQUEST_FLAG_N     'ไม่อ้างอิงฏีกา
            optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True
            Call optRefReqFlag_Click(CA_REF_REQ_FLAG_NO)
            
            Select Case SASDGetValue(gSaSc, lngSout, "REF_CHEQUE_FLAG")
               Case REF_CHEQUE_FLAG_0
                  optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).value = True
                  Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_0)
                  
               Case REF_CHEQUE_FLAG_1
                  optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True
                  Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_1)
                  
                  txtRefCheque.Text = SASDGetValue(gSaSc, lngSout, "REF_CHEQUE_NO")
                  mRefChequeID = SASDGetValue(gSaSc, lngSout, "REF_CHEQUE_ID")
                  mReqId = SASDGetValue(gSaSc, lngSout, "REQ_ID")
                  mReqPerID = SASDGetValue(gSaSc, lngSout, "REQ_PER_ID")
                  
               Case REF_CHEQUE_FLAG_2
                  optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True
                  Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_2)
                  
                  txtRefA2Cheque.Text = SASDGetValue(gSaSc, lngSout, "REF_A2_CHEQUE_NO")
                  mRefA2ChequeID = SASDGetValue(gSaSc, lngSout, "REF_A2_CHEQUE_ID")
                  txtRcpTf.Text = SASDGetValue(gSaSc, lngSout, "REF_A2_RCP_NO")
                  mRefRcpID = SASDGetValue(gSaSc, lngSout, "REF_A2_RCP_ID")
            
               Case REF_CHEQUE_FLAG_5
                  optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).value = True
                  Call optRefChequeFlag_Click(CA_REF_CHEQUE_FLAG_3)
                  
                  txtReceiveCheque.Text = SASDGetValue(gSaSc, lngSout, "REF_RV_CHEQUE_NO")
                  lblDetail.Caption = "อ้างอิงเอกสารขอถอนคืนเลขที่: " & SASDGetValue(gSaSc, lngSout, "WD_DOC_NO")
                  mACCS384_ReceiveID = SASDGetValue(gSaSc, lngSout, "REF_RECEIVE_ID")
                  
            End Select
            
      Case REF_REQUEST_PV      'อ้างอิงเช็คค่าจ้าง
         optRefReqFlag(CA_REF_PV_FLAG_YES).value = True
         Call optRefReqFlag_Click(CA_REF_PV_FLAG_YES)
         
         If mMergeFlag = "Y" Then
              mqCArray.Clear
               RowCount = val(gSaSc.SASDGetValue(lngSout, "ROW_COUNT"))
               Set cls = New clsPipeData
               
               If RowCount > 0 Then
                     Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_REF_CQ.REF_COUNT, lngSout)
                     Call cls.SetValue(COL_REF_CQ.REF_CHEQUE_ID, "REF_CHEQUE_ID")
                     Call cls.SetValue(COL_REF_CQ.REF_CHEQUE_DATE, "REF_CHEQUE_DATE")
                     Call cls.SetValue(COL_REF_CQ.REF_CHEQUE_NO, "REF_CHEQUE_NO")
                     Call cls.SetValue(COL_REF_CQ.REF_REQ_NO, "REF_REQ_NO")
                     Call cls.SetValue(COL_REF_CQ.REF_BUDGET_YEAR, "REF_BUDGET_YEAR")
                     Call cls.SetValue(COL_REF_CQ.REF_CHEQUE_AMT, "REF_CHEQUE_AMT")
                     Call cls.SetValue(COL_REF_CQ.REF_CHEQUE_CAN_PAY, "REF_CHEQUE_CAN_PAY")
                     
                     For i = 1 To RowCount
                        ReDim pData(0 To COL_REF_CQ.REF_COUNT) As String
                        pData(COL_REF_CQ.REF_CUT_SEQ) = i
                        pData(COL_REF_CQ.REF_CHEQUE_ID) = cls.GetValue(COL_REF_CQ.REF_CHEQUE_ID)
                        pData(COL_REF_CQ.REF_CHEQUE_DATE) = ThaiDate(cls.GetValue(COL_REF_CQ.REF_CHEQUE_DATE))
                        pData(COL_REF_CQ.REF_CHEQUE_NO) = cls.GetValue(COL_REF_CQ.REF_CHEQUE_NO)
                        pData(COL_REF_CQ.REF_REQ_NO) = cls.GetValue(COL_REF_CQ.REF_REQ_NO)
                        pData(COL_REF_CQ.REF_BUDGET_YEAR) = cls.GetValue(COL_REF_CQ.REF_BUDGET_YEAR)
                        pData(COL_REF_CQ.REF_CHEQUE_AMT) = Format_Money(cls.GetValue(COL_REF_CQ.REF_CHEQUE_AMT))
                        pData(COL_REF_CQ.REF_CHEQUE_CAN_PAY) = Format_Money(cls.GetValue(COL_REF_CQ.REF_CHEQUE_CAN_PAY))
                        mqCArray.Add pData
                     Next i
               End If
         Else
               txtPVNo.Text = SASDGetValue(gSaSc, lngSout, "PV_CHEQUE_NO")
               mPVId = SASDGetValue(gSaSc, lngSout, "PV_ID")
               txtPVRemainAmt.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "AVAILABLE_AMT"))
               mRefChequeID = SASDGetValue(gSaSc, lngSout, "REF_CHEQUE_ID")
         End If
   
   End Select
   
   mskDate(CA_CHEQUE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CHEQUE_DATE"))
   txtChequeNo.Text = SASDGetValue(gSaSc, lngSout, "CHEQUE_NO")
   txtPayee.Text = SASDGetValue(gSaSc, lngSout, "PAYEE")
   
   txtBFAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "BF_AMT"))
   txtChequeAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "CHEQUE_AMT"))
   mChequeAmt = val(UnFormat_Number(txtChequeAmount.Text))
   txtCFAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "CF_AMT"))
   
   mStatus = SASDGetValue(gSaSc, lngSout, "STATUS")
   mChequeStatusCancel = IIf(mStatus = "N", True, False)
   lblChequeStatus.Caption = "สถานะ : " & IIf(mStatus = "N", "ยกเลิก", "ปกติ")
   mPrintFlag = IIf(SASDGetValue(gSaSc, lngSout, "PRINT_FLAG") = "Y", True, False)
   mCashedFlag = IIf(SASDGetValue(gSaSc, lngSout, "CASHED_FLAG") = "Y", True, False)
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   cboCreateName.Text = SASDGetValue(gSaSc, lngSout, "CREATE_NAME")
   
   GetCheque = True
   
BEFORE_EXIT:
   mqCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetCheque")
   Err.Raise gErrhandler.LastErrNo, "GetCheque", gErrhandler.LastErrMsg
End Function

Private Function InsertCheque() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim oldBudgetYear As String
   
   Dim i As Long
   Dim iMergeRowIndex As Long
   
   Dim recCount As Integer
   Dim strData() As String
   Dim cls As clsPipeData

   InsertCheque = False
   
   strServiceName = "A3_InsCheque"

   lngSin = gSaSc.SASDAlloc
   
   oldBudgetYear = ""
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
     
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BOOK_BANK_ID", mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_NO", Trim$(txtChequeNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_DATE", DateDMY2YMD(mskDate(CA_CHEQUE_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PAYEE", Trim$(txtPayee.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_AMT", Format_Number(txtChequeAmount.Text, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREATE_NAME", Trim$(cboCreateName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ESTIMATE_TAX", mEstimateTax) Then GoTo BEFORE_EXIT
   
   'เช็คอ้างอิงฏีกา
   If optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True Then
         If Not SASDAddVar(gSaSc, lngSin, "REF_REQ_FLAG", REF_REQUEST_FLAG_Y) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqId) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, lngSin, "REQ_PER_ID", mReqPerID) Then
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_3) Then
               GoTo BEFORE_EXIT
         End If
      
    'เช็คไม่อ้างอิงฏีกา
   ElseIf optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True Then
         If Not SASDAddVar(gSaSc, lngSin, "REF_REQ_FLAG", REF_REQUEST_FLAG_N) Then GoTo BEFORE_EXIT
         
         If optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).value = True Then
            If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_0) Then GoTo BEFORE_EXIT
                    
         ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True Then
            If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_1) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_ID", mRefChequeID) Then GoTo BEFORE_EXIT
            
         ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then
            If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_2) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, lngSin, "REF_A2_CHEQUE_ID", mRefA2ChequeID) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, lngSin, "REF_A2_RCP_ID", mRefRcpID) Then GoTo BEFORE_EXIT
            
         ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).value = True Then
            If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_5) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_ID", mACCS384_ReceiveID) Then GoTo BEFORE_EXIT
         End If
   
     'เช็คค่าจ้าง
   ElseIf optRefReqFlag(CA_REF_PV_FLAG_YES).value = True Then
         If Not SASDAddVar(gSaSc, lngSin, "REF_REQ_FLAG", REF_REQUEST_PV) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "PV_ID", mPVId) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_4) Then GoTo BEFORE_EXIT
            
         If chkMerge.value = Unchecked Then    ' กรณีไม่รวมเช็ค
            mMergeFlag = "N"
            recCount = 1

            If Not SASDAddVar(gSaSc, lngSin, "MERGE_FLAG", mMergeFlag) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", recCount) Then GoTo BEFORE_EXIT

            If Not SASDAddVar_Array(gSaSc, lngSin, "REF_CHEQUE_ID", mRefChequeID, 0) Then GoTo BEFORE_EXIT
            If Not SASDAddVar_Array(gSaSc, lngSin, "REF_CQ_REMAIN_AMT", Unformat_Money(txtPVRemainAmt.Text), 0) Then GoTo BEFORE_EXIT
            
         Else 'กรณีรวมเช็ค
            mMergeFlag = "Y"
            recCount = 0
            
            If Not SASDAddVar(gSaSc, lngSin, "MERGE_FLAG", mMergeFlag) Then GoTo BEFORE_EXIT
            
            'ใช้ปีงบประมาณของรายการแรกเป็น ปีงบประมาณอ้างอิง
            oldBudgetYear = mqCArray(1, COL_REF_CQ.REF_BUDGET_YEAR)
            
            For i = 1 To mqCArray.ItemCount
               If oldBudgetYear = mqCArray(i, COL_REF_CQ.REF_BUDGET_YEAR) Then
                  recCount = recCount + 1
                  If Not SASDAddVar_Array(gSaSc, lngSin, "REF_CHEQUE_ID", mqCArray(i, COL_REF_CQ.REF_CHEQUE_ID), iMergeRowIndex) Then
                     GoTo BEFORE_EXIT
                  End If
                  iMergeRowIndex = iMergeRowIndex + 1
               Else
                  MsgBox "มีเช็คบางฉบับที่ไม่ได้หักเงินที่ปีงบประมาณเดียวกัน กรุณาระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
                  GoTo BEFORE_EXIT
               End If
               
               oldBudgetYear = mqCArray(i, COL_REF_CQ.REF_BUDGET_YEAR)
            Next i
            
            If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", recCount) Then GoTo BEFORE_EXIT
         End If
         
'      recCount = 0
'      For i = 1 To mCArray.ItemCount
'         If ToDbl(mCArray(i, COL_OFFICER_PAYMENT.PAY_AMT)) > 0 Then
'            recCount = recCount + 1
'            If Not SASDAddVar(gSaSc, lngSin, "EXP_ID", mCArray(i, COL_OFFICER_PAYMENT.EXP_ID)) Then GoTo BEFORE_EXIT
'            If Not SASDAddVar(gSaSc, lngSin, "ACC_ID", mCArray(i, COL_OFFICER_PAYMENT.ACC_ID)) Then GoTo BEFORE_EXIT
'            If Not SASDAddVar(gSaSc, lngSin, "AMT", mCArray(i, COL_OFFICER_PAYMENT.PAY_AMT)) Then GoTo BEFORE_EXIT
'         End If
'      Next i
'      If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", recCount) Then
'         GoTo BEFORE_EXIT
'      End If
         
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mChequeID = SASDGetValue(gSaSc, lngSout, "CHEQUE_ID")
   
   InsertCheque = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertCheque")
   Err.Raise gErrhandler.LastErrNo, "InsertCheque", gErrhandler.LastErrMsg
End Function

Private Function DeleteCheque() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim oldBudgetYear As String
   
   Dim i As Integer
   Dim strData() As String
   Dim recCount As Integer
   Dim cls As clsPipeData

   DeleteCheque = False
   
   strServiceName = "A3_DelCheque"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_ID", mChequeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
     
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
      
   DeleteCheque = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteCheque")
   Err.Raise gErrhandler.LastErrNo, "DeleteCheque", gErrhandler.LastErrMsg
End Function

Private Function UpdateCheque() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim oldBudgetYear As String
   
   Dim i As Integer
   Dim strData() As String
   Dim recCount As Integer
   Dim cls As clsPipeData

   UpdateCheque = False
   
   strServiceName = "A3_UpdCheque"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_ID", mChequeID) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "BOOK_BANK_ID", mcArrayBookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_NO", Trim$(txtChequeNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_DATE", DateDMY2YMD(mskDate(CA_CHEQUE_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PAYEE", Trim$(txtPayee.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREATE_NAME", Trim$(cboCreateName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_AMT", Format_Number(txtChequeAmount.Text, 2, False)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
      
   oldBudgetYear = ""
   
   'เช็คอ้างอิงฏีกา
   If optRefReqFlag(CA_REF_REQ_FLAG_YES).value = True Then
      If Not SASDAddVar(gSaSc, lngSin, "REF_REQ_FLAG", REF_REQUEST_FLAG_Y) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqId) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "REQ_PER_ID", mReqPerID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_3) Then GoTo BEFORE_EXIT
      
   'เช็คไม่อ้างอิงฏีกา
   ElseIf optRefReqFlag(CA_REF_REQ_FLAG_NO).value = True Then
      If Not SASDAddVar(gSaSc, lngSin, "REF_REQ_FLAG", REF_REQUEST_FLAG_N) Then GoTo BEFORE_EXIT
      
      If optRefChequeFlag(CA_REF_CHEQUE_FLAG_0).value = True Then
         If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_0) Then GoTo BEFORE_EXIT
         
      ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True Then
         If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_1) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqId) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "REQ_PER_ID", mReqPerID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_ID", mRefChequeID) Then GoTo BEFORE_EXIT
                  
      ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then
         If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_2) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "REF_A2_CHEQUE_ID", mRefA2ChequeID) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "REF_A2_RCP_ID", mRefRcpID) Then GoTo BEFORE_EXIT
      
      ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_3).value = True Then
            If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_5) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_ID", mACCS384_ReceiveID) Then GoTo BEFORE_EXIT
      End If
      
     ElseIf optRefReqFlag(CA_REF_PV_FLAG_YES).value = True Then
         If Not SASDAddVar(gSaSc, lngSin, "REF_REQ_FLAG", REF_REQUEST_PV) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "PV_ID", mPVId) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", REF_CHEQUE_FLAG_4) Then GoTo BEFORE_EXIT
            
         If chkMerge.value = Unchecked Then    ' กรณีไม่รวมเช็ค
            mMergeFlag = "N"
            recCount = 1

            If Not SASDAddVar(gSaSc, lngSin, "MERGE_FLAG", mMergeFlag) Then GoTo BEFORE_EXIT
            If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", recCount) Then GoTo BEFORE_EXIT

            If Not SASDAddVar_Array(gSaSc, lngSin, "REF_CHEQUE_ID", mRefChequeID, 0) Then GoTo BEFORE_EXIT
            
         Else 'กรณีรวมเช็ค
            mMergeFlag = "Y"
            recCount = 0
            
            If Not SASDAddVar(gSaSc, lngSin, "MERGE_FLAG", mMergeFlag) Then GoTo BEFORE_EXIT
            
            For i = 1 To mqCArray.ItemCount
               If i = 1 Then oldBudgetYear = mqCArray(i, COL_REF_CQ.REF_BUDGET_YEAR)
               
               If oldBudgetYear = mqCArray(i, COL_REF_CQ.REF_BUDGET_YEAR) Then
                  recCount = recCount + 1
                  If Not SASDAddVar_Array(gSaSc, lngSin, "REF_CHEQUE_ID", mqCArray(i, COL_REF_CQ.REF_CHEQUE_ID), i - 1) Then GoTo BEFORE_EXIT
               Else
                  MsgBox "มีเช็คบางฉบับที่ไม่ได้หักเงินที่ปีงบประมาณเดียวกัน กรุณาระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
                  GoTo BEFORE_EXIT
               End If
               
               oldBudgetYear = mqCArray(i, COL_REF_CQ.REF_BUDGET_YEAR)
            Next i
            
            If Not SASDAddVar(gSaSc, lngSin, "RECORD_COUNT", recCount) Then GoTo BEFORE_EXIT
         End If
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateCheque = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateCheque")
   Err.Raise gErrhandler.LastErrNo, "UpdateCheque", gErrhandler.LastErrMsg
End Function

Private Function SearchChequeEx() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strRefChequeFlag
   Dim strFromChequeNo As String
   Dim strPayee As String
   Dim refChequeAmt As String
   Dim calBalanceAmt As Double

   SearchChequeEx = False
   
   strServiceName = "A3_SrhChequeEx"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   
   If optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True Then
      strRefChequeFlag = REF_CHEQUE_FLAG_1
      strFromChequeNo = txtRefCheque.Text
   ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then
      strRefChequeFlag = REF_CHEQUE_FLAG_2
      strFromChequeNo = txtRefA2Cheque.Text
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REF_CHEQUE_FLAG", strRefChequeFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_CHEQUE_NO", strFromChequeNo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   If optRefChequeFlag(CA_REF_CHEQUE_FLAG_1).value = True Then
      mRefChequeID = Replace(SASDGetValue(gSaSc, lngSout, "CHEQUE_ID"), "|", "")
   ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then
      mRefA2ChequeID = Replace(SASDGetValue(gSaSc, lngSout, "RV_CHEQUE_ID"), "|", "")
   End If
   
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
   
   strPayee = Replace(SASDGetValue(gSaSc, lngSout, "PAYEE"), "|", "")
   
'   If Len(txtPayee.Text) = 0 Then
'      txtPayee.Text = Replace(SASDGetValue(gSaSc, lngSout, "PAYEE"), "|", "")
'   End If
  If Len(txtPayee.Text) = 0 Then
      If Len(strPayee) > 0 Then
         txtPayee.Text = strPayee
      ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then
         txtPayee.Text = IIf(gUser.ORG_CENTER = "Y", "กระทรวงการคลัง", "สำนักงานคลังจังหวัด")
      End If
   End If
'   If Len(cboCreateName.Text) = 0 Then
'      cboCreateName.Text = Replace(SASDGetValue(gSaSc, lngSout, "CREATE_NAME"), "|", "")
'   End If

   mRcpBookBankId = Replace(SASDGetValue(gSaSc, lngSout, "BOOK_BANK_ID"), "|", "")

   If mRcpBookBankId <> "" Then
      Call SetBookBankByBookBankId(mRcpBookBankId)
   ElseIf optRefChequeFlag(CA_REF_CHEQUE_FLAG_2).value = True Then
      Call SetBookBank(BOOK_BANK_TYPE_C)
   End If
   
   calBalanceAmt = val(UnFormat_Number(txtBFAmount.Text))
   refChequeAmt = Replace(SASDGetValue(gSaSc, lngSout, "CHEQUE_AMT"), "|", "")
   txtChequeAmount.Text = Format_Number(refChequeAmt)
   
   calBalanceAmt = calBalanceAmt + val(refChequeAmt)
   txtBFAmount.Text = Format_Number(str(calBalanceAmt))
   
   SearchChequeEx = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchChequeEx")
   Err.Raise gErrhandler.LastErrNo, "SearchChequeEx", gErrhandler.LastErrMsg
End Function

Private Function SearchReceiveCheque() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strRefChequeFlag
   Dim strFromChequeNo As String

   SearchReceiveCheque = False
   
   strServiceName = "A3_SrhReceiveCheque"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_ID", mACCS384_ReceiveID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CHEQUE_NO", Trim(txtReceiveCheque.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   Dim wdDocNo As String
   
   If Len(Replace(SASDGetValue(gSaSc, lngSout, "BOOK_BANK_ID"), "|", "")) > 0 Then
      mBookBankId = Replace(SASDGetValue(gSaSc, lngSout, "BOOK_BANK_ID"), "|", "")
       Call SetBookBankByBookBankId(mBookBankId)
   End If
   
   wdDocNo = Replace(SASDGetValue(gSaSc, lngSout, "WD_DOC_NO"), "|", "")
   
   txtReceiveCheque.Text = Replace(SASDGetValue(gSaSc, lngSout, "CHEQUE_NO"), "|", "")
   lblDetail.Caption = "อ้างอิงเอกสารขอถอนคืนเลขที่: " & wdDocNo
   txtChequeAmount.Text = Format_Number(Replace(SASDGetValue(gSaSc, lngSout, "CHEQUE_AMT"), "|", ""))
       
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
    
    mACCS384_ReceiveID = Replace(SASDGetValue(gSaSc, lngSout, "RECEIVE_ID"), "|", "")

   SearchReceiveCheque = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchReceiveCheque")
   Err.Raise gErrhandler.LastErrNo, "SearchReceiveCheque", gErrhandler.LastErrMsg
End Function

Private Function SearchReceipt() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strOrgID As String
   Dim bbType As String
   
   SearchReceipt = False
   
   strServiceName = "A3_SrhTfReceipt"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
     
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RCP_NO", Trim$(txtRcpTf.Text)) Then: GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
      
   txtRcpTf.Text = Replace(SASDGetValue(gSaSc, lngSout, "RCP_NO"), "|", "")
   mRefRcpID = Replace(SASDGetValue(gSaSc, lngSout, "RCP_ID"), "|", "")
   mRefA2ChequeID = ""
   mRcpBookBankId = Replace(SASDGetValue(gSaSc, lngSout, "BOOK_BANK_ID"), "|", "")
   mRcpBookBankName = Replace(SASDGetValue(gSaSc, lngSout, "BOOK_BANK_NAME"), "|", "")
   bbType = Replace(SASDGetValue(gSaSc, lngSout, "BOOK_BANK_TYPE"), "|", "")
   txtChequeAmount.Text = Format_Number(Replace(SASDGetValue(gSaSc, lngSout, "RCP_AMT"), "|", ""))
   txtChequeAmount.Enabled = False
   
   Call SetBookBank(bbType)
        
   If mskDate(CA_CHEQUE_DATE).Text = gConstMskDate Then
      mskDate(CA_CHEQUE_DATE).Text = ThaiDate(gCurrentDate)
   End If
   
   SearchReceipt = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchReceipt")
   Err.Raise gErrhandler.LastErrNo, "SearchChequeEx", gErrhandler.LastErrMsg
End Function

Private Function ListPVExpChequeD() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   ListPVExpChequeD = False
   If mCArray.ItemCount > 0 Then: mCArray.Clear

   'Validate
   'If Not ValidateData Then GoTo BEFORE_EXIT
   'get data
  

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PV_ID", mPVId) Then: GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_LstPVExpChequeD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
  
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_OFFICER_PAYMENT.count, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL_OFFICER_PAYMENT.count - 1) As String
   
'   ReDim out_REF_ID(Rowcount) As String
'   ReDim out_doc_date(Rowcount) As String
'   ReDim out_Doc_no(Rowcount) As String
'   ReDim out_VL_ID(Rowcount) As String
'   ReDim out_REF_TYPE(Rowcount) As Integer
   
   Call cls.SetValue(COL_OFFICER_PAYMENT.EXP_ID, "EXP_ID")
   Call cls.SetValue(COL_OFFICER_PAYMENT.ACC_ID, "ACC_ID")
   Call cls.SetValue(COL_OFFICER_PAYMENT.EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL_OFFICER_PAYMENT.DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL_OFFICER_PAYMENT.PAID_AMT, "PAID_AMT")
   
   For i = 0 To RowCount - 1
      pData(COL_OFFICER_PAYMENT.EXP_ID) = cls.GetValue(COL_OFFICER_PAYMENT.EXP_ID)
      pData(COL_OFFICER_PAYMENT.ACC_ID) = cls.GetValue(COL_OFFICER_PAYMENT.ACC_ID)
      pData(COL_OFFICER_PAYMENT.EXP_NAME) = cls.GetValue(COL_OFFICER_PAYMENT.EXP_NAME)
      pData(COL_OFFICER_PAYMENT.DEBIT_AMT) = Format_Money(cls.GetValue(COL_OFFICER_PAYMENT.DEBIT_AMT))
      pData(COL_OFFICER_PAYMENT.PAID_AMT) = Format_Money(cls.GetValue(COL_OFFICER_PAYMENT.PAID_AMT))
      pData(COL_OFFICER_PAYMENT.AVAILABLE_AMT) = Format_Money(ToDbl(pData(COL_OFFICER_PAYMENT.DEBIT_AMT)) - ToDbl(pData(COL_OFFICER_PAYMENT.PAID_AMT)))
      mCArray.Add pData
   Next i
   
   ListPVExpChequeD = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ListPVExpChequeD")
   Err.Raise gErrhandler.LastErrNo, "ListPVExpChequeD", gErrhandler.LastErrMsg
End Function

Private Sub OnGridChange()
On Error GoTo ErrHandle
Dim bVal As Boolean
   
   bVal = (mMainMode = Add) Or (mMainMode = edit)

   If mqCArray.ItemCount > 0 Then
      cmdDelCheque.Enabled = bVal
      
      cmdMoveUp.Enabled = bVal And grdMergeCq.ItemCount > 1 And grdMergeCq.Row > 1
      cmdMoveDown.Enabled = bVal And grdMergeCq.ItemCount > 1 And grdMergeCq.Row < grdMergeCq.ItemCount
   Else
      cmdDelCheque.Enabled = False
      cmdMoveUp.Enabled = False
      cmdMoveDown.Enabled = False
   End If

         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGridChange")
   Err.Raise gErrhandler.LastErrNo, "OnGridChange", gErrhandler.LastErrMsg
End Sub

Private Sub SwapChequeRows(ByRef pArray As CgrdArray, ByVal pFromRowIndex As Long, ByVal pToRowIndex As Long)
On Error GoTo ErrHandle
Dim temp As Variant

   Call pArray.MoveRow(pToRowIndex, pFromRowIndex)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SwapChequeRows")
   Err.Raise gErrhandler.LastErrNo, "SwapChequeRows", gErrhandler.LastErrMsg
End Sub

