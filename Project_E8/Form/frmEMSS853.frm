VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS853 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7965
   ClientLeft      =   15
   ClientTop       =   2400
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7965
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   30
      TabIndex        =   94
      Top             =   -90
      Width           =   11670
      Begin VB.Frame frmBidWinner 
         BackColor       =   &H00E8EFE0&
         Height          =   4995
         Left            =   60
         TabIndex        =   98
         Top             =   1350
         Width           =   11535
         Begin VB.ComboBox cboConPrv 
            Height          =   315
            Left            =   2715
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   2550
            Width           =   2355
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   13
            Left            =   9540
            Picture         =   "frmEMSS853.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9540
            Picture         =   "frmEMSS853.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   4140
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBIDDER_COMPANY 
            Height          =   315
            Left            =   2715
            TabIndex        =   19
            Top             =   3360
            Width           =   7200
            _ExtentX        =   12700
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
         Begin EMS.SmartTextBox txtREMARK 
            Height          =   315
            Left            =   2715
            TabIndex        =   20
            Top             =   3750
            Width           =   7200
            _ExtentX        =   12700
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
         Begin EMS.SmartTextBox txtBIDDER_NAME 
            Height          =   315
            Left            =   2715
            TabIndex        =   6
            Top             =   210
            Width           =   7200
            _ExtentX        =   12700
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
         Begin EMS.SmartTextBox txtBIDDER_COMP_NO 
            Height          =   315
            Left            =   2715
            TabIndex        =   18
            Top             =   2970
            Width           =   2370
            _ExtentX        =   4180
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
         Begin EMS.SmartTextBox txtTOTAL_PRICE 
            Height          =   315
            Left            =   2715
            TabIndex        =   21
            Top             =   4140
            Width           =   2370
            _ExtentX        =   4180
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtBIDDER_NO 
            Height          =   315
            Left            =   2715
            TabIndex        =   10
            Top             =   990
            Width           =   2370
            _ExtentX        =   4180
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   8220
            TabIndex        =   22
            Top             =   4140
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBIDDER_MOO 
            Height          =   315
            Left            =   7545
            TabIndex        =   11
            Top             =   990
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtBIDDER_ROAD 
            Height          =   315
            Left            =   2700
            TabIndex        =   14
            Top             =   1770
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   60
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
         Begin EMS.SmartTextBox txtBIDDER_TUMBON 
            Height          =   315
            Left            =   7545
            TabIndex        =   15
            Top             =   1770
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtBIDDER_AMPHUR 
            Height          =   315
            Left            =   2715
            TabIndex        =   16
            Top             =   2160
            Width           =   7200
            _ExtentX        =   12700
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   13
            Left            =   8220
            TabIndex        =   8
            Top             =   600
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBIDDER_SOI 
            Height          =   315
            Left            =   7545
            TabIndex        =   13
            Top             =   1380
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtBIDDER_BUILDING 
            Height          =   315
            Left            =   2715
            TabIndex        =   12
            Top             =   1380
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtBIDDER_ADDRESS 
            Height          =   315
            Left            =   2715
            TabIndex        =   24
            Top             =   4530
            Width           =   7200
            _ExtentX        =   12700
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
         Begin MSMask.MaskEdBox txtBIDDER_CARD_ID 
            Height          =   315
            Left            =   2715
            TabIndex        =   7
            Top             =   600
            Width           =   1710
            _ExtentX        =   3016
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2325
            TabIndex        =   152
            Top             =   4560
            Width           =   300
         End
         Begin VB.Label Label52 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อาคาร/หมู่บ้าน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1605
            TabIndex        =   151
            Top             =   1410
            Width           =   1020
         End
         Begin VB.Label Label57 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ซอย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7185
            TabIndex        =   150
            Top             =   1410
            Width           =   300
         End
         Begin VB.Label Label48 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ออกบัตร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7275
            TabIndex        =   149
            Top             =   630
            Width           =   900
         End
         Begin VB.Label lblDisposalDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จำหน่าย"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   7290
            TabIndex        =   112
            Top             =   4200
            Width           =   885
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บ้านเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1965
            TabIndex        =   111
            Top             =   1020
            Width           =   660
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดขายรวม"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1770
            TabIndex        =   110
            Top             =   4200
            Width           =   855
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5130
            TabIndex        =   109
            Top             =   4200
            Width           =   285
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1950
            TabIndex        =   108
            Top             =   3795
            Width           =   675
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ทะเบียนการค้า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1230
            TabIndex        =   107
            Top             =   3030
            Width           =   1395
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบริษัท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2010
            TabIndex        =   106
            Top             =   3405
            Width           =   615
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บัตรประชาชน"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1290
            TabIndex        =   105
            Top             =   630
            Width           =   1335
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ประมูลได้"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1665
            TabIndex        =   104
            Top             =   210
            Width           =   960
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมู่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7275
            TabIndex        =   103
            Top             =   1020
            Width           =   210
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถนน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2280
            TabIndex        =   102
            Top             =   1800
            Width           =   345
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "แขวง/ตำบล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6660
            TabIndex        =   101
            Top             =   1800
            Width           =   825
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อำเภอ/เขต"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1845
            TabIndex        =   100
            Top             =   2190
            Width           =   780
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จังหวัด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2160
            TabIndex        =   99
            Top             =   2610
            Width           =   465
         End
      End
      Begin VB.Frame frmDocDesc 
         BackColor       =   &H00E8EFE0&
         Height          =   4995
         Left            =   60
         TabIndex        =   135
         Top             =   1350
         Visible         =   0   'False
         Width           =   11535
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   7095
            Picture         =   "frmEMSS853.frx":0E00
            Style           =   1  'Graphical
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   450
            Width           =   375
         End
         Begin VB.CommandButton cmdSavePayout 
            Caption         =   "พิมพ์บันทึกข้อตกลง"
            Height          =   375
            Left            =   9660
            TabIndex        =   69
            Top             =   4470
            Width           =   1755
         End
         Begin VB.OptionButton optpay 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ข้าพเจ้าได้ชำระเงินมัดจำ ทันที"
            Height          =   315
            Index           =   1
            Left            =   1665
            TabIndex        =   64
            Top             =   1230
            Value           =   -1  'True
            Width           =   4095
         End
         Begin VB.OptionButton optpay 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ข้าพเจ้าได้ชำระเงินทั้งหมด เป็นค่าซื้อของทั้งหมดทันที"
            Height          =   315
            Index           =   0
            Left            =   1665
            TabIndex        =   63
            Top             =   870
            Width           =   4095
         End
         Begin VB.Frame Frame1 
            BackColor       =   &H00E8EFE0&
            Height          =   1215
            Left            =   1950
            TabIndex        =   139
            Top             =   1980
            Width           =   3555
            Begin EMS.SmartTextBox txtAccDisPayDocNo 
               Height          =   315
               Left            =   1680
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   270
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   0
               MaxLength       =   40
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
            Begin EMS.SmartTextBox txtAccDisPayDate 
               Height          =   315
               Left            =   1680
               TabIndex        =   157
               TabStop         =   0   'False
               Top             =   690
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่มัดจำใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   345
               TabIndex        =   141
               Top             =   330
               Width           =   1275
            End
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่มัดจำใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   390
               TabIndex        =   140
               Top             =   750
               Width           =   1230
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            Height          =   1215
            Left            =   6540
            TabIndex        =   136
            Top             =   1980
            Width           =   3555
            Begin EMS.SmartTextBox txtAccComDocNo 
               Height          =   315
               Left            =   1500
               TabIndex        =   68
               TabStop         =   0   'False
               Top             =   270
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   0
               MaxLength       =   40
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
            Begin EMS.SmartTextBox txtAccComDate 
               Height          =   315
               Left            =   1500
               TabIndex        =   158
               TabStop         =   0   'False
               Top             =   690
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label40 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   585
               TabIndex        =   138
               Top             =   720
               Width           =   855
            End
            Begin VB.Label Label44 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   540
               TabIndex        =   137
               Top             =   330
               Width           =   900
            End
         End
         Begin EMS.SmartTextBox txtNOTE_WRITE_AT 
            Height          =   315
            Left            =   1665
            TabIndex        =   60
            Top             =   450
            Width           =   3300
            _ExtentX        =   5821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   50
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "สำนักเครื่องกลและสื่อสาร"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   2
            Left            =   5790
            TabIndex        =   61
            Top             =   450
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtNOTE_ERN_PERCENT 
            Height          =   315
            Left            =   2415
            TabIndex        =   65
            Top             =   1590
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   99.99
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
         Begin EMS.SmartTextBox txtNOTE_ERN_AMT 
            Height          =   315
            Left            =   4560
            TabIndex        =   66
            Top             =   1590
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin EMS.SmartTextBox txtNOTE_REMAIN_AMT 
            Height          =   315
            Left            =   8370
            TabIndex        =   153
            TabStop         =   0   'False
            Top             =   1590
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   2
            MaxValue        =   9999999999999.99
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
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เขียนที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1110
            TabIndex        =   148
            Top             =   480
            Width           =   495
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5445
            TabIndex        =   147
            Top             =   510
            Width           =   315
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "คิดเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3780
            TabIndex        =   146
            Top             =   1650
            Width           =   780
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ร้อยละ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1935
            TabIndex        =   145
            Top             =   1650
            Width           =   450
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6360
            TabIndex        =   144
            Top             =   1650
            Width           =   285
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ค้างชำระเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7170
            TabIndex        =   143
            Top             =   1650
            Width           =   1170
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10155
            TabIndex        =   142
            Top             =   1650
            Width           =   285
         End
      End
      Begin VB.Frame frmDOHDesc 
         BackColor       =   &H00F6CB8E&
         Height          =   4995
         Left            =   60
         TabIndex        =   96
         Top             =   1350
         Width           =   11535
         Begin VB.CheckBox chkSpecPrice 
            Caption         =   "กำหนดราคาขายเอง"
            Height          =   345
            Left            =   2190
            TabIndex        =   26
            Top             =   3900
            Width           =   1665
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   29
            Top             =   3780
            Width           =   1485
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   31
            Top             =   4500
            Width           =   1485
         End
         Begin VB.CheckBox chkReceiveObj 
            Caption         =   "ผู้ซื้อไม่มารับของ"
            Height          =   345
            Left            =   6720
            TabIndex        =   28
            Top             =   3900
            Width           =   1995
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   30
            Top             =   4140
            Width           =   1485
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   3645
            Left            =   30
            TabIndex        =   25
            Top             =   90
            Width           =   11415
            _ExtentX        =   20135
            _ExtentY        =   6429
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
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
            FormatStyle(1)  =   "frmEMSS853.frx":1500
            FormatStyle(2)  =   "frmEMSS853.frx":165C
            FormatStyle(3)  =   "frmEMSS853.frx":170C
            FormatStyle(4)  =   "frmEMSS853.frx":17C0
            FormatStyle(5)  =   "frmEMSS853.frx":1898
            FormatStyle(6)  =   "frmEMSS853.frx":1950
            ImageCount      =   0
            PrinterProperties=   "frmEMSS853.frx":1A30
         End
         Begin EMS.SmartTextBox txtPredictPrice 
            Height          =   315
            Left            =   4185
            TabIndex        =   27
            Top             =   3900
            Width           =   1890
            _ExtentX        =   3334
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   99999999999.99
            MaxLength       =   17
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
         Begin VB.Label Label18 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   6180
            TabIndex        =   97
            Top             =   3930
            Width           =   315
         End
      End
      Begin VB.Frame frmP126DESC 
         BackColor       =   &H00F6CB8E&
         Height          =   4995
         Left            =   60
         TabIndex        =   113
         Top             =   1350
         Visible         =   0   'False
         Width           =   11535
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   2325
            Picture         =   "frmEMSS853.frx":1C08
            Style           =   1  'Graphical
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   1260
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   5
            Left            =   2325
            Picture         =   "frmEMSS853.frx":2308
            Style           =   1  'Graphical
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   6
            Left            =   2325
            Picture         =   "frmEMSS853.frx":2A08
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   4380
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   7
            Left            =   6255
            Picture         =   "frmEMSS853.frx":3108
            Style           =   1  'Graphical
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   1260
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   8
            Left            =   6255
            Picture         =   "frmEMSS853.frx":3808
            Style           =   1  'Graphical
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   9
            Left            =   10215
            Picture         =   "frmEMSS853.frx":3F08
            Style           =   1  'Graphical
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   1260
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   10
            Left            =   10215
            Picture         =   "frmEMSS853.frx":4608
            Style           =   1  'Graphical
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin EMS.SmartTextBox txtAuditPos 
            Height          =   315
            Left            =   1020
            TabIndex        =   33
            Top             =   870
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   4
            Left            =   1020
            TabIndex        =   34
            Top             =   1260
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAccPos 
            Height          =   315
            Left            =   1020
            TabIndex        =   37
            Top             =   2400
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   5
            Left            =   1020
            TabIndex        =   38
            Top             =   2790
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSenderPos 
            Height          =   315
            Left            =   1020
            TabIndex        =   41
            Top             =   3990
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   6
            Left            =   1020
            TabIndex        =   42
            Top             =   4380
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtStorePos 
            Height          =   315
            Left            =   4950
            TabIndex        =   45
            Top             =   870
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   7
            Left            =   4950
            TabIndex        =   46
            Top             =   1260
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtH_StorePos 
            Height          =   315
            Left            =   4950
            TabIndex        =   49
            Top             =   2400
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   8
            Left            =   4950
            TabIndex        =   50
            Top             =   2790
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAppPos 
            Height          =   315
            Left            =   8910
            TabIndex        =   53
            Top             =   870
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   9
            Left            =   8910
            TabIndex        =   54
            Top             =   1260
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtH_OffPos 
            Height          =   315
            Left            =   8910
            TabIndex        =   57
            Top             =   2400
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   10
            Left            =   8910
            TabIndex        =   58
            Top             =   2790
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboAuditName 
            Height          =   315
            Left            =   1020
            TabIndex        =   32
            Top             =   480
            Width           =   2445
            _ExtentX        =   4313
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
         Begin EMS.ComboSelect cboAccName 
            Height          =   315
            Left            =   1020
            TabIndex        =   36
            Top             =   2010
            Width           =   2445
            _ExtentX        =   4313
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
         Begin EMS.ComboSelect cboSenderName 
            Height          =   315
            Left            =   1020
            TabIndex        =   40
            Top             =   3600
            Width           =   2445
            _ExtentX        =   4313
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
         Begin EMS.ComboSelect cboStoreName 
            Height          =   315
            Left            =   4950
            TabIndex        =   44
            Top             =   480
            Width           =   2445
            _ExtentX        =   4313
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
         Begin EMS.ComboSelect cboH_StroeName 
            Height          =   315
            Left            =   4950
            TabIndex        =   48
            Top             =   2010
            Width           =   2445
            _ExtentX        =   4313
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
         Begin EMS.ComboSelect cboAppName 
            Height          =   315
            Left            =   8910
            TabIndex        =   52
            Top             =   480
            Width           =   2445
            _ExtentX        =   4313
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
         Begin EMS.ComboSelect cboH_OffName 
            Height          =   315
            Left            =   8910
            TabIndex        =   56
            Top             =   2010
            Width           =   2445
            _ExtentX        =   4313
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
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   600
            TabIndex        =   134
            Top             =   1320
            Width           =   360
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   360
            TabIndex        =   133
            Top             =   900
            Width           =   600
         End
         Begin VB.Label Label34 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   180
            TabIndex        =   132
            Top             =   480
            Width           =   840
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   600
            TabIndex        =   131
            Top             =   2850
            Width           =   360
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   360
            TabIndex        =   130
            Top             =   2430
            Width           =   600
         End
         Begin VB.Label Label38 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   90
            TabIndex        =   129
            Top             =   2040
            Width           =   990
         End
         Begin VB.Label Label39 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   570
            TabIndex        =   128
            Top             =   4440
            Width           =   360
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   330
            TabIndex        =   127
            Top             =   4020
            Width           =   600
         End
         Begin VB.Label Label42 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   360
            TabIndex        =   126
            Top             =   3660
            Width           =   840
         End
         Begin VB.Label Label43 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4560
            TabIndex        =   125
            Top             =   1320
            Width           =   360
         End
         Begin VB.Label Label45 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4320
            TabIndex        =   124
            Top             =   900
            Width           =   600
         End
         Begin VB.Label Label46 
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3960
            TabIndex        =   123
            Top             =   480
            Width           =   1020
         End
         Begin VB.Label Label47 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4560
            TabIndex        =   122
            Top             =   2850
            Width           =   360
         End
         Begin VB.Label Label49 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4320
            TabIndex        =   121
            Top             =   2430
            Width           =   600
         End
         Begin VB.Label Label50 
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4110
            TabIndex        =   120
            Top             =   2040
            Width           =   840
         End
         Begin VB.Label Label51 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8490
            TabIndex        =   119
            Top             =   1320
            Width           =   360
         End
         Begin VB.Label Label53 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8250
            TabIndex        =   118
            Top             =   900
            Width           =   600
         End
         Begin VB.Label Label54 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8310
            TabIndex        =   117
            Top             =   510
            Width           =   1020
         End
         Begin VB.Label Label55 
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าหน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7680
            TabIndex        =   116
            Top             =   2070
            Width           =   1290
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8250
            TabIndex        =   115
            Top             =   2430
            Width           =   600
         End
         Begin VB.Label Label58 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8490
            TabIndex        =   114
            Top             =   2850
            Width           =   360
         End
      End
      Begin VB.Frame fra_User 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   400
         Left            =   60
         TabIndex        =   86
         Top             =   6340
         Width           =   11535
         Begin EMS.SmartTextBox txtCreate_DateTime 
            Height          =   315
            Left            =   3750
            TabIndex        =   90
            Top             =   60
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546"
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
         Begin EMS.SmartTextBox txtCreate_User 
            Height          =   315
            Left            =   840
            TabIndex        =   88
            Top             =   45
            Width           =   1770
            _ExtentX        =   3122
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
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
            Left            =   9450
            TabIndex        =   161
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6480
            TabIndex        =   162
            Top             =   60
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label60 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8640
            TabIndex        =   164
            Top             =   120
            Width           =   765
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5880
            TabIndex        =   163
            Top             =   120
            Width           =   555
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2985
            TabIndex        =   89
            Top             =   120
            Width           =   690
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   315
            TabIndex        =   87
            Top             =   105
            Width           =   435
         End
      End
      Begin VB.Frame frabutt 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "&H00E0E0E0&"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   60
         TabIndex        =   95
         Top             =   150
         Width           =   11580
         Begin VB.CheckBox chkDenyFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ซื้อไม่มารับของทั้งหมด"
            Height          =   345
            Left            =   1410
            TabIndex        =   0
            Top             =   30
            Width           =   1995
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   6750
            Picture         =   "frmEMSS853.frx":4D08
            Style           =   1  'Graphical
            TabIndex        =   92
            TabStop         =   0   'False
            Top             =   60
            Width           =   405
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   3105
            TabIndex        =   83
            TabStop         =   0   'False
            Top             =   420
            Width           =   405
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   10935
            TabIndex        =   81
            TabStop         =   0   'False
            Top             =   60
            Width           =   405
         End
         Begin EMS.SmartTextBox txtBUDGET_YEAR 
            Height          =   315
            Left            =   5625
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   420
            Width           =   1095
            _ExtentX        =   1931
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
         Begin EMS.SmartTextBox txtP126_DOC_NO 
            Height          =   315
            Left            =   9075
            TabIndex        =   2
            Top             =   60
            Width           =   1830
            _ExtentX        =   3228
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   0
            Left            =   5625
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   60
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDOC_NO 
            Height          =   315
            Left            =   1425
            TabIndex        =   3
            Top             =   420
            Width           =   1650
            _ExtentX        =   2910
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin EMS.SmartTextBox txtDOC_DATE 
            Height          =   315
            Left            =   9075
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   420
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดประกาศ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7935
            TabIndex        =   85
            Top             =   480
            Width           =   1095
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ประกาศ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   450
            TabIndex        =   82
            Top             =   480
            Width           =   930
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-26"
            ForeColor       =   &H000000FF&
            Height          =   270
            Left            =   7980
            TabIndex        =   80
            Top             =   90
            Width           =   1050
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4230
            TabIndex        =   84
            Top             =   480
            Width           =   1350
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26"
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   0
            Left            =   4590
            TabIndex        =   91
            Top             =   90
            Width           =   960
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   60
         TabIndex        =   154
         Top             =   960
         Width           =   10005
         _ExtentX        =   17648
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
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   0
      TabIndex        =   93
      Top             =   6740
      Width           =   11655
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   9120
         TabIndex        =   77
         Top             =   0
         Width           =   1245
      End
      Begin VB.CommandButton cmdCancelEqDisposalY 
         Caption         =   "ยกเลิก พ.1-26"
         Height          =   375
         Left            =   8610
         TabIndex        =   159
         Top             =   0
         Width           =   1400
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   4320
         TabIndex        =   74
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   70
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3240
         TabIndex        =   73
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2160
         TabIndex        =   72
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1080
         TabIndex        =   71
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10380
         TabIndex        =   79
         Top             =   0
         Width           =   1245
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10380
         TabIndex        =   78
         Top             =   0
         Width           =   1245
      End
      Begin VB.CommandButton cmdConfirm 
         Caption         =   "ยืนยันการรับของ"
         Height          =   375
         Left            =   5400
         TabIndex        =   75
         Top             =   0
         Width           =   1800
      End
      Begin VB.CommandButton CmdCancel_Confirm 
         Caption         =   "ยกเลิกยืนยันการรับของ"
         Height          =   375
         Left            =   5400
         TabIndex        =   76
         Top             =   0
         Width           =   1800
      End
      Begin VB.CommandButton cmdSendPay 
         Caption         =   "ส่งการเงิน"
         Height          =   375
         Left            =   7200
         TabIndex        =   155
         Top             =   0
         Width           =   1400
      End
      Begin VB.CommandButton cmdCancelSendPay 
         Caption         =   "ยกเลิกส่งการเงิน"
         Height          =   375
         Left            =   7200
         TabIndex        =   156
         Top             =   0
         Width           =   1400
      End
      Begin VB.CommandButton cmdCancelEqDisposalN 
         Caption         =   "ไม่ยกเลิก พ.1-26"
         Height          =   375
         Left            =   8610
         TabIndex        =   160
         Top             =   0
         Width           =   1400
      End
   End
End
Attribute VB_Name = "frmEMSS853"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS853"
Private Const SCREEN_ID = "EMSS853"
Private Const TITLE_NAME = "บันทึกข้อมูลผลการขายทอดตลาด"

Const TEXTBOX_BACK_COLOR_DISABLED As Long = &HE0E0E0
Const TEXTBOX_BACK_COLOR_ENABLED As Long = &HFFFFFF

Private mConPrv() As String
Private mConPrvID As String
Private mConPrvName As String
Private mDetailDeny As Boolean
Private mDetailNotDeny As Boolean
Private Const MAIN_WIDTH = 11550
Private Const MAIN_HEIGHT = 6630
Private Const MAIN_TOP = -45
Private Const MAIN_LEFT = 90
'############# command #####################
Private Const FBUTTOM_WIDTH = 11445
Private Const FBUTTOM_HEIGHT = 510
Private Const FBUTTOM_TOP = 6660
Private Const FBUTTOM_LEFT = 90

Private Const CONST_COL_COUNT = 17
Private Const CONST_NO = 0
Private Const CONST_TIMES_YEAR = 1 '  ครั้งที่ / ปี
Private Const CONST_DOH_NO = 2 '   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 3 ' รายละเอียดเครื่องจักรกล
Private Const CONST_ESTIMATE_VALUE = 4 ' ราคาประเมินตามสภาพที่เป็นจริง
Private Const CONST_PRESENT_VALUE = 5 ' ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ
Private Const CONST_PRICE_MIN = 6 '   ประเมินราคาขั้นต่ำ
Private Const CONST_PRICE_SALES = 7 ' ราคาขาย
Private Const CONST_REMARK = 8 ' หมายเหตุ
Private Const CONST_DISPOSAL_D_ID = 9 ' Id ของ DISPOSAL_D
Private Const CONST_DISPOSAL_ID = 10 ' Id ของ DISPOSAL
Private Const CONST_APPROVE_ID = 11 '  Id ของ APPROVE_ID
Private Const CONST_DOH_ID = 12 '   ID เครื่องจักรกล
Private Const CONST_JN2_ID = 13 '   ID ของ จน.2
Private Const CONST_P126_ID = 14
Private Const CONST_FIX_PRICE_FLAG = 15
Private Const CONST_DENY_FLAG = 16

Private Const CONST_PAY_TYPE_P = "P"
Private Const CONST_PAY_TYPE_C = "C"
Private Const CONST_N = "N"
Private Const CONST_Y = "Y"
Private out_AMT As String

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMasterMode As TypeMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Type T_P126_DOC_INFO
   P126_DOC_NO As String
   P126_ID As String
   DISPOSAL_ID As String
   DOC_STATUS As String
   PAY_STATUS As String
End Type

Private Const APPR_EQ_DISPOSAL_ACC_YES = "Y"
Private Const APPR_EQ_DISPOSAL_ACC_NO = "N"

Private mP126DocInfo As T_P126_DOC_INFO
Private mServiceOption As String
Private mOBJECT_CODE As String
Private mAccImplementFlag As Boolean
Private mRcpStatus As String
Private mFlagERNAMTChange As Boolean
Private mflagERNPerChange As Boolean

Public Property Let gOBJECT_CODE(pData As String)
   mOBJECT_CODE = pData
End Property

Private Sub cboAccName_Change()
   txtAccPos.Text = cboAccName.Text2
End Sub

Private Sub cboAccName_Click()
   txtAccPos.Text = cboAccName.Text2
End Sub

Private Sub cboAppName_Change()
   txtAppPos.Text = cboAppName.Text2
End Sub

Private Sub cboAppName_Click()
   txtAppPos.Text = cboAppName.Text2
End Sub

Private Sub cboAuditName_Change()
   txtAuditPos.Text = cboAuditName.Text2
End Sub

Private Sub cboAuditName_Click()
   txtAuditPos.Text = cboAuditName.Text2
End Sub

Private Sub cboH_OffName_Change()
   txtH_OffPos.Text = cboH_OffName.Text2
End Sub

Private Sub cboH_OffName_Click()
   txtH_OffPos.Text = cboH_OffName.Text2
End Sub

Private Sub cboH_StroeName_Change()
   txtH_StorePos.Text = cboH_StroeName.Text2
End Sub

Private Sub cboH_StroeName_Click()
   txtH_StorePos.Text = cboH_StroeName.Text2
End Sub

Private Sub cboSenderName_Change()
   txtSenderPos.Text = cboSenderName.Text2
End Sub

Private Sub cboSenderName_Click()
   txtSenderPos.Text = cboSenderName.Text2
End Sub

Private Sub cboStoreName_Change()
   txtStorePos.Text = cboStoreName.Text2
End Sub

Private Sub cboStoreName_Click()
   txtStorePos.Text = cboStoreName.Text2
End Sub


Private Sub chkSpecPrice_Click()
   If chkSpecPrice.value = 1 Then
      txtPredictPrice.enabled = True
   Else
      txtPredictPrice.enabled = False
   End If
End Sub

Private Sub cmdAddDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Len(mP126DocInfo.DISPOSAL_ID) = 0 Then
      If Len(txtDOC_NO.Text) = 0 Then
         Call MsgBox("กรุณาเลือกเลขที่ประกาศ", vbOKOnly, MSG_TITLE_QUESTION)
         mLock.UnlockUI
         If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not LoadDocNoData("D", txtDOC_NO.Text) Then
         mLock.UnlockUI
         If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not Validate_Year(txtBUDGET_YEAR, True) Then
      GoTo BEFORE_EXIT
   End If
   Call ShowPopupDetail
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

Private Sub cmdCancelEqDisposalY_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim ErrCode As Long
   Dim blnNotEditData As Boolean
   
    If MsgBox(GetMsg(Confirmation, "ยกเลิก พ.1-26 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelEquipDisposal("Y") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(ErrCode, "S", mP126DocInfo.P126_ID, blnNotEditData) Then
      GoTo BEFORE_EXIT
   End If
   
   Call Chk_Enable_Master(ErrCode)
   Call CheckNotEditData(blnNotEditData)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelEqDisposalY_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelEqDisposalN_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim ErrCode As Long
   Dim blnNotEditData As Boolean
   
   If MsgBox(GetMsg(Confirmation, "ไม่ยกเลิก พ.1-26 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelEquipDisposal("N") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(ErrCode, "S", mP126DocInfo.P126_ID, blnNotEditData) Then
      GoTo BEFORE_EXIT
   End If
   
   Call Chk_Enable_Master(ErrCode)
   Call CheckNotEditData(blnNotEditData)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelEqDisposalN_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSendPay_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim blnNotEditData As Boolean
   Dim ErrCode As Long
   
   If MsgBox(GetMsg(Confirmation, "ส่งการเงิน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mServiceOption = APPR_EQ_DISPOSAL_ACC_YES
   
   If Not ApprEqDispAcc Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(ErrCode, "S", mP126DocInfo.P126_ID, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   Call CheckNotEditData(blnNotEditData)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprAcc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSendPay_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim blnNotEditData As Boolean
   Dim ErrCode As Long
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกส่งการเงิน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mServiceOption = APPR_EQ_DISPOSAL_ACC_NO
   
   If Not ApprEqDispAcc Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(ErrCode, "S", mP126DocInfo.P126_ID, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   Call CheckNotEditData(blnNotEditData)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelApprAcc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CmdCancel_Confirm_Click()
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
   Dim blnNotEditData As Boolean
   Dim sDocNo As String
   Dim ErrCode As Long
   
   If MsgBox("ต้องการยกเลิกปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmToDB("R", "ไม่สามารถยกเลิกปรับปรุงทะเบียนได้") Then GoTo BEFORE_EXIT
   
   ''cmdAdd.Enabled = cBoolTag(cmdAdd.Tag)    'True
   'cmdEdit.Enabled = False
   'cmdDelete.Enabled = False
   'cmdExit.Enabled = True
   'cmdConfirm.Enabled = cBoolTag(cmdConfirm.Tag)    'True
   'CmdCancel_Confirm.Enabled = False
   'cmdPrint.Enabled = False
   sDocNo = mP126DocInfo.P126_DOC_NO
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   
   Call txtP126_DOC_NO.SetTextWithOutChangeEvent(sDocNo)
   If Not LoadData(ErrCode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   Call CheckNotEditData(blnNotEditData)
   mLock.UnlockUI
   If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdCancel_Confirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirm_Click()
   On Error GoTo ErrHandle

   Dim blnNotEditData As Boolean
   Dim sCode As String
   Dim ErrCode As Long
   
   mScreenMasterMode.Mode = Accept

   Call bSetUI(mScreenMasterMode.Mode)

   If MskDate(0).Visible And MskDate(0).enabled Then
      MskDate(0).SetFocus
   End If
            
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim iRow As Long
   Dim sDohNo As String
   Dim i As Long
   If grdEX.Row > 0 Then
      If mCArray.ItemCount > 0 Then
         iRow = grdEX.Row
         sDohNo = mCArray.data(iRow, CONST_DOH_NO)
         If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกล " & sDohNo & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         
         Call mCArray.Remove(grdEX.RowIndex(grdEX.Row))
         For i = 0 To mCArray.ItemCount - 1
            mCArray.data(i + 1, CONST_NO) = i + 1
         Next
         Call CalculateAveragePriceSales
         mCGridEx.Rebind
         
         If grdEX.ItemCount <> 0 Then
           grdEX.Row = iRow
         Else
            txtPredictPrice.Text = ""
            chkReceiveObj.value = False
            chkSpecPrice.value = False
         End If
         Call Chk_Enable_Cmd_Detail
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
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
   mScreenMasterMode.Mode = Edit
   Call bSetUI(mScreenMasterMode.Mode)
   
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

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'   '************** Mode add **********
'   If mScreenMasterMode.Mode = Add Then
'      Call Add_Data_To_Grid(True)
'      Call ClearData_Detail
'      mLock.UnlockUI
'      'If cmdFind(1).enabled Then cmdFind(1).SetFocus
'      GoTo BEFORE_EXIT
'   End If

   '************** Mode Edit **********
   Call Add_Data_To_Grid(False)
   Call FillData
   Call CalculateAveragePriceSales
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

Private Sub cmdFind_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
      Call ShowPopUpP126DocNo
      mLock.UnlockUI
      If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
   ElseIf Index = 1 Then
      Call ShowPopUpDocNo
      mLock.UnlockUI
      If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   End If
   Set mVSP = Nothing
   Set mReport = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintMin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function initF126() As clsF126
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim ErrCode As String
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim sMskDate As String
   Dim s As String
   Dim r As Long
   Dim i As Long
   Dim n As Long
   Dim sData As clsF126
   Dim detail As clsF126Detail
   Set sData = New clsF126
   Set detail = New clsF126Detail
   
   Call sData.Initialize
   
   '*********************** LOAD DATA FOR PRINT ****************************'
   pInSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ID", mP126DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   mServiceName = "E8_GetEQDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   s = gSaSc.SASDGetValue(pOutSASD, "RET_CODE")
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      ErrCode = RET_DATA_NOT_FOUND
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ พ.1-26"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      ErrCode = RET_INVALID_NOT_NULL
      s = gSaSc.SASDGetValue(pOutSASD, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   sData.setIsShowMoney = True
   sData.setDocNo = gSaSc.SASDGetValue(pOutSASD, "P126_DOC_NO")
   sData.setDocType = CONST_DOCTYPE_MACHINE
   sData.setF104No = ""
   sData.setF104Date = ""
   sData.setF128No = ""
   sData.setF128Date = ""
   
   sData.setOtherDocNo = gSaSc.SASDGetValue(pOutSASD, "DOC_NO")
   sData.setOtherDocDate = gSaSc.SASDGetValue(pOutSASD, "DOC_DATE")

   
   sData.setOldOrgName = ""
   sData.setOldOrgCode = ""
   
   sData.setSendDocNo = ""
   sData.setSendDocDate = ""
   
   sData.setOldOrgName = gUser.Org_Name
   sData.setOldOrgCode = gUser.Org_Code
   sData.setNewOrgName = gSaSc.SASDGetValue(pOutSASD, "BIDDER_NAME")
   sData.setNewOrgCode = ""
   
   sData.setSupplierName = ""
   sData.setDocDate = gSaSc.SASDGetValue(pOutSASD, "P126_DOC_DATE")
   sData.setPaymentPeriod = SmartIIf(sData.getDocDate = "", "", GetPeriod(ThaiDate(sData.getDocDate)))

   sData.setAuditName = gSaSc.SASDGetValue(pOutSASD, "P126_AUDIT_NAME")
   sData.setApprName = gSaSc.SASDGetValue(pOutSASD, "P126_APPR_NAME")
   sData.setAccName = gSaSc.SASDGetValue(pOutSASD, "P126_ACC_NAME")
   sData.setStoreName = gSaSc.SASDGetValue(pOutSASD, "P126_STORE_NAME")
   sData.setApprDate = gSaSc.SASDGetValue(pOutSASD, "P126_APPR_DATE")

   sData.setAccDate = gSaSc.SASDGetValue(pOutSASD, "P126_ACC_DATE")

   sData.setStoreDate = gSaSc.SASDGetValue(pOutSASD, "P126_STORE_DATE")


   sData.setSenderDate = gSaSc.SASDGetValue(pOutSASD, "P126_SENDER_DATE")
   sData.setSenderName = gSaSc.SASDGetValue(pOutSASD, "P126_SENDER_NAME")

   
   sData.setHeadStoreName = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_STORE_NAME")
   sData.setHeadStoredate = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_STORE_DATE")

   sData.setHeadOffName = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_OFF_NAME")
   sData.setHeadOffPos = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_OFF_POS")

   sData.setTotalPrice = gSaSc.SASDGetValue(pOutSASD, "TOTAL_PRICE")
   sData.setNoteErnAmt = gSaSc.SASDGetValue(pOutSASD, "NOTE_ERN_AMT")

   n = val(gSaSc.SASDGetValue(pOutSASD, "ROW_COUNT"))
   For i = 0 To n - 1
      Set detail = New clsF126Detail
      detail.setItemCount = "1"
      detail.setUnit = "คัน"
      detail.setDOHCode = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NO", i)
      If detail.getDOHCode <> "" Then
         detail.setDOHCode = Format_Machine(detail.getDOHCode)
      End If
      detail.setDetail = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NAME", i)
      detail.setAmount = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_SALES", i), 2, True)
      
      detail.setMakeCode = SASDGetValue_Array(gSaSc, pOutSASD, "EQ_MAKE_CODE", i)
      detail.GroupName = SASDGetValue_Array(gSaSc, pOutSASD, "EQ_TYPE_NAME", i)
      detail.MakeName = SASDGetValue_Array(gSaSc, pOutSASD, "EQ_MAKE_NAME", i)
      detail.LicenseNum = SASDGetValue_Array(gSaSc, pOutSASD, "LICENSE_NUM", i)
      detail.ChassisNum = SASDGetValue_Array(gSaSc, pOutSASD, "CHASSIS_NUM", i)
      detail.EngineNum = SASDGetValue_Array(gSaSc, pOutSASD, "ENGINE_CUR_NUM", i)
      
      Call sData.AddDetail(detail)
   Next
   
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
   Dim blnNotEditData As Boolean
   Dim sDocNo As String
   Dim sTemp As String
   Dim ErrCode As Long
   
   If Not Validate_Master Then GoTo BEFORE_EXIT
   sDocNo = Trim$(txtP126_DOC_NO.Text)
   
   If mScreenMasterMode.Mode = Accept Then
      If MskDate(1).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, lblDisposalDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(0) = True
            If MskDate(1).Visible And MskDate(1).enabled Then MskDate(1).SetFocus
            GoTo BEFORE_EXIT
      End If
   
      If MsgBox("ต้องการปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
         If Not ConfirmToDB("C", "ไม่สามารถปรับปรุงทะเบียนได้") Then GoTo BEFORE_EXIT
      End If
      
   Else
   
      Call CalculateAveragePriceSales
      If mScreenMasterMode.Mode = Add Then
         If Not Save_ToDB(False) Then GoTo BEFORE_EXIT
      Else
         If Not Save_ToDB(True) Then GoTo BEFORE_EXIT
      End If
   End If

   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   txtP126_DOC_NO.SetTextWithOutChangeEvent (sDocNo)
   If Not LoadData(ErrCode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   Call CheckNotEditData(blnNotEditData)
   mLock.UnlockUI
   If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
   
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

Private Sub initEQDisposal(ByRef sDataNoteHeader As clsDisposal, ByRef sCode As String)
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim sMskDate As String
   Dim ErrCode As String
   Dim s As String
   Dim r As Long
   Dim i As Long
   Dim n As Long
   pInSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ID", sCode) Then GoTo BEFORE_EXIT

   mServiceName = "E8_GetEQDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   s = gSaSc.SASDGetValue(pOutSASD, "RET_CODE")
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      ErrCode = RET_DATA_NOT_FOUND
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ พ.1-26"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      ErrCode = RET_INVALID_NOT_NULL
      s = gSaSc.SASDGetValue(pOutSASD, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   sDataNoteHeader.NOTE_AT = gSaSc.SASDGetValue(pOutSASD, "NOTE_WRITE_AT")
   sDataNoteHeader.NOTE_DATE = Trim(gSaSc.SASDGetValue(pOutSASD, "NOTE_WRITE_DATE"))
   sMskDate = sDataNoteHeader.NOTE_DATE
   If sMskDate <> "" Then
      sDataNoteHeader.NOTE_DAY = val(Mid$(sDataNoteHeader.NOTE_DATE, 9, 2))
      sDataNoteHeader.NOTE_MONTH = LongMonthTH(val(Mid$(sDataNoteHeader.NOTE_DATE, 6, 2)))
      sDataNoteHeader.NOTE_YEAR = val(left$(sDataNoteHeader.NOTE_DATE, 4)) + 543
      sDataNoteHeader.NOTE_DATE = ThaiDate(sMskDate, True)
   End If
   
   sDataNoteHeader.BIDER_NAME = gSaSc.SASDGetValue(pOutSASD, "BIDDER_NAME")
   sDataNoteHeader.BIDER_NO = gSaSc.SASDGetValue(pOutSASD, "BIDDER_NO")
   sDataNoteHeader.BIDER_MOO = gSaSc.SASDGetValue(pOutSASD, "BIDDER_MOO")
   sDataNoteHeader.BIDER_ROAD = gSaSc.SASDGetValue(pOutSASD, "BIDDER_ROAD")
   
   sDataNoteHeader.BIDER_TUMBON = gSaSc.SASDGetValue(pOutSASD, "BIDDER_TUMBON")
   sDataNoteHeader.BIDER_AMPHUR = gSaSc.SASDGetValue(pOutSASD, "BIDDER_AMPHUR")
   sDataNoteHeader.BIDER_PROVINCE = gSaSc.SASDGetValue(pOutSASD, "BIDDER_PROVINCE")
   
   sDataNoteHeader.BIDER_CARD_ID = gSaSc.SASDGetValue(pOutSASD, "BIDDER_CARD_ID")
   sDataNoteHeader.BIDER_CARD_ID_DATE = gSaSc.SASDGetValue(pOutSASD, "BIDDER_CARD_ISSUE_DATE")
   sMskDate = sDataNoteHeader.BIDER_CARD_ID_DATE
   If sMskDate <> "" Then
      sDataNoteHeader.BIDER_CARD_ID_DATE = val(Mid$(sDataNoteHeader.BIDER_CARD_ID_DATE, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.BIDER_CARD_ID_DATE, 6, 2))) & " " & val(left$(sDataNoteHeader.BIDER_CARD_ID_DATE, 4)) + 543
   End If
'   sDataNoteHeader.BIDER_CARD_ID_EX_DATE = gSASc.SASDGetValue(pOutSASD, "BIDDER_CARD_ISSUE_DATE")
   
   sDataNoteHeader.PERCENT = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "NOTE_ERN_PERCENT")), 2, False)
   
   sDataNoteHeader.COMMITTEE_SALES1 = gSaSc.SASDGetValue(pOutSASD, "COMMITTEE_SALES1")
   sDataNoteHeader.COMMITTEE_SALES2 = gSaSc.SASDGetValue(pOutSASD, "COMMITTEE_SALES2")
   sDataNoteHeader.COMMITTEE_SALES3 = gSaSc.SASDGetValue(pOutSASD, "COMMITTEE_SALES3")
   
   sDataNoteHeader.ANN_ERN_AMT = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "ANN_ERN_AMT")), 2, True)
   sDataNoteHeader.ANN_ERN_AMT_TH = modUtil.ConvertBathtoString(val(gSaSc.SASDGetValue(pOutSASD, "ANN_ERN_AMT")))
   If Trim(sDataNoteHeader.ANN_ERN_AMT) = "" Then
      sDataNoteHeader.ANN_ERN_AMT = "-"
      sDataNoteHeader.ANN_ERN_AMT_TH = "-"
   End If
   
   If Trim(gSaSc.SASDGetValue(pOutSASD, "NOTE_PAY_TYPE")) = CONST_PAY_TYPE_C Then
      sDataNoteHeader.AMT1 = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "TOTAL_PRICE")), 2, True)
      sDataNoteHeader.AMT1_TH = modUtil.ConvertBathtoString(val(gSaSc.SASDGetValue(pOutSASD, "TOTAL_PRICE")))
      sDataNoteHeader.AMT2 = "-"
      sDataNoteHeader.AMT2_TH = "-"
      sDataNoteHeader.AMT3 = "-"
      sDataNoteHeader.AMT3_TH = "-"
   Else
      sDataNoteHeader.AMT1 = "-"
      sDataNoteHeader.AMT1_TH = "-"
      sDataNoteHeader.AMT2 = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "NOTE_ERN_AMT")), 2, True)
      sDataNoteHeader.AMT2_TH = modUtil.ConvertBathtoString(val(gSaSc.SASDGetValue(pOutSASD, "NOTE_ERN_AMT")))
      sDataNoteHeader.AMT3 = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "NOTE_REMAIN_AMT")), 2, True)
      sDataNoteHeader.AMT3_TH = modUtil.ConvertBathtoString(val(gSaSc.SASDGetValue(pOutSASD, "NOTE_REMAIN_AMT")))
   End If
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSavePayout_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim sDataDisposal As clsDisposal
   Dim mReport As ClsRptEMSF805
   Set mReport = New ClsRptEMSF805
   
   Set sDataDisposal = New clsDisposal
   
   Call initEQDisposal(sDataDisposal, mP126DocInfo.P126_ID)
   
   mReport.C_FORM_NUMBER = "EMSF805"
   
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
   Set mReport.SetNoteHeader = sDataDisposal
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintMin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Refresh_Tab_Control(Me)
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

Private Sub setTab()
   stbDetail.AddMenu ("รายละเอียดผู้ประมูลได้")
   stbDetail.AddMenu ("รายละเอียดเครื่องจักรกล")
   stbDetail.AddMenu ("รายละเอียดบันทึกข้อตกลงฯ")
   stbDetail.AddMenu ("รายละเอียด พ.1-26")
   stbDetail.ShowMenu
End Sub

Private Sub SetCbo()
   cboAccName.Clone = gCboOfficer
   cboAppName.Clone = gCboOfficer
   cboAuditName.Clone = gCboOfficer
   cboH_OffName.Clone = gCboOfficer
   cboH_StroeName.Clone = gCboOfficer
   cboSenderName.Clone = gCboOfficer
   cboStoreName.Clone = gCboOfficer
   cboAccName.LockLevel = cbsOffice
   cboAppName.LockLevel = cbsOffice
   cboAuditName.LockLevel = cbsOffice
   cboH_OffName.LockLevel = cbsOffice
   cboH_StroeName.LockLevel = cbsOffice
   cboSenderName.LockLevel = cbsOffice
   cboStoreName.LockLevel = cbsOffice
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call bSetUI(mScreenMasterMode.Mode)
   Call InitGrid
   Call setTab
   Call TabModify
   Call SetCbo
   If Not modCombo.LoadDataCboProvince(cboConPrv, mConPrv(), True) Then GoTo BEFORE_EXIT
   frmBidWinner.BackColor = COLOR_TAB_PANEL
   frmDocDesc.BackColor = COLOR_TAB_PANEL
   frmDOHDesc.BackColor = COLOR_TAB_PANEL
   frmP126DESC.BackColor = COLOR_TAB_PANEL
   Frame1.BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
   chkReceiveObj.BackColor = COLOR_TAB_PANEL
   chkSpecPrice.BackColor = COLOR_TAB_PANEL
   optpay(0).BackColor = COLOR_TAB_PANEL
   optpay(1).BackColor = COLOR_TAB_PANEL
   txtNOTE_ERN_AMT.MaxValue = ToDbl(txtTOTAL_PRICE.Text)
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
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSS853 Is Nothing Then Set frmEMSS853 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
   On Error GoTo ErrHandle
   '   fraMain.Top = MAIN_TOP
   '   fraMain.Width = MAIN_WIDTH
   '   fraMain.Height = MAIN_HEIGHT
   '   fraMain.Left = MAIN_LEFT
   '
   '   frmBidWinner.BorderStyle = 0
   '   frmDocDesc.BorderStyle = 0
   '   fra_User.BorderStyle = 0
   '
   '   fraButtom.Top = FBUTTOM_TOP
   '   fraButtom.Height = FBUTTOM_HEIGHT
   '   fraButtom.Width = FBUTTOM_WIDTH
   '   fraButtom.Left = FBUTTOM_LEFT
   
   If gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
      lblDisposalDate.Caption = "วันที่รับของ/รับเงินครบ"
      lblDisposalDate.ForeColor = &H0&
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim aCols() As GXColumn
   Dim nCols As Long
   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ครั้งที่/ปี", 1, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 6, jgexAlignLeft)
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 4, jgexAlignRight)
   Else
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignRight, , , False)
   End If
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 4, jgexAlignRight)
   Else
      Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignRight, , , False)
   End If
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 3, jgexAlignRight)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาขาย", 3, jgexAlignRight)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "หมายเหตุ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DISPOSAL_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "P126_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "FIX_PRICE_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DENY_FLAG", 0, jgexAlignCenter, , , False)
   Call CrateGrid(grdEX, aCols, 19)
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Set mCGridEx = New CGridEX
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   grdEX.AllowDelete = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind(0).tag = gE8_CMD_SERACH
   cmdConfirm.tag = gE8_CMD_CONFIRM
   CmdCancel_Confirm.tag = gE8_CMD_CANCEL_CONFIRM
   cmdPrint.tag = gE8_CMD_PRINT
   cmdSavePayout.tag = gE8_CMD_PRINT & "-EMSF805"
   cmdSendPay.tag = "SEND-PAY"
   cmdCancelSendPay.tag = "CANCEL-SEND-PAY"
   cmdCancelEqDisposalY.tag = "CANCEL-EQ-DISP-Y"
   cmdCancelEqDisposalN.tag = "CANCEL-EQ-DISP-N"
   
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   
   Dim UI As control
   Dim sBlank As String
   sBlank = ""
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         stbDetail.Visible = True
         stbDetail.Selected(0) = True
         Me.frmBidWinner.Visible = True
         Me.frmDOHDesc.Visible = False
         Me.frmDocDesc.Visible = False
         Me.frmP126DESC.Visible = False
         cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    ' True
         cmdSave.Visible = False: cmdSave.enabled = False
         cmdCancel.Visible = False: cmdCancel.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
         cmdConfirm.Visible = False: cmdConfirm.enabled = False
         cmdPrint.Visible = False: cmdPrint.enabled = False
         CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
         cmdSendPay.Visible = False: cmdSendPay.enabled = False
         cmdCancelSendPay.Visible = False: cmdCancelSendPay.enabled = False
         cmdCancelEqDisposalY.Visible = False: cmdCancelEqDisposalY.enabled = False
         cmdCancelEqDisposalN.Visible = False: cmdCancelEqDisposalN.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtP126_DOC_NO.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
                  UI.BackColor = TEXTBOX_BACK_COLOR_DISABLED
               Else
                  UI.Locked = False
                  UI.enabled = True
                  UI.TabStop = True
                  UI.BackColor = TEXTBOX_BACK_COLOR_ENABLED
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               UI.BackColor = TEXTBOX_BACK_COLOR_DISABLED
               If UI.name = "MskDate" Then
                  UI.Text = gConstMskDate
               End If
               If UI.name = "txtBIDDER_CARD_ID" Then
                  UI.Text = gConstCardIDFormat
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdSearch.name Then
                  UI.enabled = cBoolTag(UI.tag)  'True
               ElseIf UI.name = cmdExit.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.enabled = cBoolTag(UI.tag)  'True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.enabled = False
               UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = False
               UI.value = 0
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
               UI.listindex = -1
            End If
         Next
         
      Case Enum_ScrMode.Add
         cmdAdd.Visible = True: cmdAdd.enabled = False
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdConfirm.Visible = False: cmdConfirm.enabled = False
         cmdPrint.Visible = False: cmdPrint.enabled = False
         CmdCancel_Confirm.Visible = False: cmdConfirm.enabled = False
         cmdSendPay.Visible = False: cmdSendPay.enabled = False
         cmdCancelSendPay.Visible = False: cmdCancelSendPay.enabled = False
         cmdCancelEqDisposalY.Visible = False: cmdCancelEqDisposalY.enabled = False
         cmdCancelEqDisposalN.Visible = False: cmdCancelEqDisposalN.enabled = False
         optpay(1).value = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name _
                  And UI.name <> txtUpdateUser.name And UI.name <> txtUpdateDate.name Then
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
                  UI.BackColor = TEXTBOX_BACK_COLOR_ENABLED
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
                  UI.BackColor = TEXTBOX_BACK_COLOR_DISABLED
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               UI.BackColor = TEXTBOX_BACK_COLOR_ENABLED
               If UI.name = "MskDate" Then
                  UI.Text = gConstMskDate
                  UI.enabled = True
               End If
               If UI.name = "txtBIDDER_CARD_ID" Then
                  UI.Text = gConstCardIDFormat
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name _
                  Or UI.name = "cmdDate" _
                  Or UI.name = cmdAddDetail.name Or UI.name = cmdEditDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.enabled = True
               UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
               UI.value = 0
               If UI.name <> chkDenyFlag.name And UI.name <> chkReceiveObj.name Then
                  UI.enabled = True
               Else
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
               UI.listindex = -1
            End If
         Next
         
         Call Chk_Enable_Cmd_Detail
         
      Case Enum_ScrMode.Edit, Enum_ScrMode.Accept
         cmdAdd.Visible = False: cmdAdd.enabled = False
         
         If enScrMode = Edit Then
            cmdEdit.Visible = True
            cmdConfirm.Visible = False
         ElseIf enScrMode = Accept Then
            cmdEdit.Visible = False
            cmdConfirm.Visible = True
         End If
         cmdEdit.enabled = False
         cmdConfirm.enabled = False
         
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdPrint.Visible = False: cmdPrint.enabled = False
         CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
         cmdSendPay.Visible = False: cmdSendPay.enabled = False
         cmdCancelSendPay.Visible = False: cmdCancelSendPay.enabled = False
         cmdCancelEqDisposalY.Visible = False: cmdCancelEqDisposalY.enabled = False
         cmdCancelEqDisposalN.Visible = False: cmdCancelEqDisposalN.enabled = False
         If enScrMode = Edit Then
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                  If UI.name = txtCreate_User.name Or UI.name = txtCreate_DateTime.name _
                     Or UI.name = txtUpdateUser.name Or UI.name = txtUpdateDate.name _
                     Or UI.name = txtDOC_NO.name Then
                     UI.Locked = True
                     UI.TabStop = False
                     UI.BackColor = TEXTBOX_BACK_COLOR_DISABLED
                  Else
                     UI.Locked = False
                     UI.TabStop = True
                     UI.BackColor = TEXTBOX_BACK_COLOR_ENABLED
                  End If
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  UI.BackColor = TEXTBOX_BACK_COLOR_ENABLED
                  If UI.name = "MskDate" Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" _
                     Or UI.name = cmdAddDetail.name Or UI.name = cmdEditDetail.name Then
                     UI.enabled = True
                  ElseIf UI.name = "cmdFind" Then
                     UI.enabled = False
                  Else
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is ComboSelect Then
                  UI.enabled = True
               ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = True
               ElseIf TypeOf UI Is OptionButton Then
                  UI.enabled = True
               ElseIf TypeOf UI Is ComboBox Then
                  UI.enabled = True
               End If
            Next
         
            Call Chk_Enable_Cmd_Detail
            
         Else
            Dim i As Long
            For i = 0 To 3
               Set UI = Array(MskDate(0), cmdDate(0), MskDate(1), cmdDate(1))(i)
               If TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  UI.BackColor = TEXTBOX_BACK_COLOR_ENABLED
                  If UI.name = "MskDate" Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.name = cmdSave.name Or UI.name = cmdCancel.name _
                     Or UI.name = "cmdDate" _
                     Or UI.name = cmdAddDetail.name Or UI.name = cmdEditDetail.name Then
                     UI.enabled = True
                  ElseIf UI.name = "cmdFind" Then
                     UI.enabled = False
                  Else
                     UI.enabled = False
                  End If
               End If
            Next i
         End If
   End Select
    

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub TabModify()
   stbDetail.ShowMenu
   stbDetail.Selected(1) = True
   stbDetail.Selected(0) = True
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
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

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearP126DocInfo
   Call mCArray.Clear
   Call mCGridEx.Rebind
   mScreenMasterMode.Mode = Add
   Call bSetUI(mScreenMasterMode.Mode)
   mLock.UnlockUI
   If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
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
   Dim P126DocNo As String
   Dim blnNotEditData As Boolean
   Dim blnEdit As Boolean
   Dim ErrCode As Long
   If mScreenMasterMode.Mode = Edit Or mScreenMasterMode.Mode = Accept Then
      blnEdit = True
   Else
      blnEdit = False
   End If
   
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)

   P126DocNo = mP126DocInfo.P126_DOC_NO
   Call ClearP126DocInfo
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If blnEdit Then
      Call txtP126_DOC_NO.SetTextWithOutChangeEvent(P126DocNo)
      If Not LoadData(ErrCode, "E", P126DocNo, blnNotEditData) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(ErrCode)
      Call CheckNotEditData(blnNotEditData)
   Else
      Call txtP126_DOC_NO.SetTextWithOutChangeEvent("")
   End If
   mLock.UnlockUI
   If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
   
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

Private Sub grdEX_SelectionChange()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call FillData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optpay_Click(Index As Integer)
   If Index = 0 Then
      txtNOTE_ERN_PERCENT.enabled = False
      txtNOTE_ERN_AMT.enabled = True
      txtNOTE_REMAIN_AMT.enabled = False
      txtNOTE_ERN_PERCENT.Text = ""
      txtNOTE_REMAIN_AMT.Text = ""
      txtNOTE_ERN_AMT.Text = txtTOTAL_PRICE.Text
      txtNOTE_ERN_AMT.MaxValue = ToDbl(txtTOTAL_PRICE.Text)
   ElseIf Index = 1 Then
      txtNOTE_ERN_PERCENT.enabled = True
      txtNOTE_ERN_AMT.enabled = True
      txtNOTE_REMAIN_AMT.enabled = False
      txtNOTE_REMAIN_AMT.Text = ""
      txtNOTE_ERN_PERCENT.Text = ""
      txtNOTE_ERN_AMT.Text = ""
      txtNOTE_REMAIN_AMT.Text = txtTOTAL_PRICE.Text
      txtNOTE_ERN_PERCENT.Text = 0
      txtNOTE_ERN_AMT.Text = 0
      txtNOTE_ERN_AMT.MaxValue = ToDbl(txtTOTAL_PRICE.Text) - 0.01
   End If
End Sub

Private Sub grdEX_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call FillData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetail_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0
         Me.frmBidWinner.Visible = True
         Me.frmDOHDesc.Visible = False
         Me.frmDocDesc.Visible = False
         Me.frmP126DESC.Visible = False
      Case 1
         Me.frmDOHDesc.Visible = True
         Me.frmDocDesc.Visible = False
         Me.frmP126DESC.Visible = False
         Me.frmBidWinner.Visible = False
         Call FillData
      Case 2
         Me.frmDOHDesc.Visible = False
         Me.frmDocDesc.Visible = True
         Me.frmP126DESC.Visible = False
          Me.frmBidWinner.Visible = False
      Case 3
         Me.frmDOHDesc.Visible = False
         Me.frmDocDesc.Visible = False
         Me.frmP126DESC.Visible = True
         Me.frmBidWinner.Visible = False
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDoc_No_Change()
   On Error GoTo ErrHandle
   mP126DocInfo.DISPOSAL_ID = ""
   txtBUDGET_YEAR.Text = ""
   txtDOC_DATE.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDOC_NO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim sCode As String
   Dim ErrCode As Long
   If KeyCode = vbKeyReturn Then
      If Trim$(txtDOC_NO.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         sCode = Trim$(txtDOC_NO.Text)
         If Not LoadDocNoData("E", sCode) Then GoTo BEFORE_EXIT
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNOTE_ERN_AMT_Change()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If
   Dim dblTotalPrice As Double
   Dim dblPercent As Double
   Dim dblErnAmt As Double
   Dim dblRemainAmt As Double
   mFlagERNAMTChange = True
   If optpay(1).value Then
      dblErnAmt = ToDbl(UnFormat_Number(txtNOTE_ERN_AMT.Text))
      dblTotalPrice = ToDbl(UnFormat_Number(txtTOTAL_PRICE.Text))
      If Not mflagERNPerChange Then
         If dblTotalPrice > 0 Then
            dblPercent = (dblErnAmt / dblTotalPrice) * 100
            If dblPercent > 99.99 Then dblPercent = 99.99
            txtNOTE_ERN_PERCENT.Text = Format$(dblPercent, "#,##0.00")
            dblRemainAmt = dblTotalPrice - dblErnAmt
            txtNOTE_REMAIN_AMT.Text = Format$(dblRemainAmt, "#,##0.00")
         End If
      End If
   End If
   mFlagERNAMTChange = False
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNOTE_ERN_AMT_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_DOC_NO_Change()
   On Error GoTo ErrHandle
   If mScreenMasterMode.Mode = Initial Then
       Call bSetUI(mScreenMasterMode.Mode)
       Call mCArray.Clear
       Call mCGridEx.Rebind
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_DOC_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_Doc_No_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtP126_DOC_NO)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_DOC_NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_DOC_NO_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim sCode As String
   Dim ErrCode As Long
   If KeyCode = vbKeyReturn Then
      If mScreenMasterMode.Mode = Initial Then
         If Trim$(txtP126_DOC_NO.Text) = "" Then
            'SendKeys "{TAB}"
         Else
            If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
               Call ShowMsgbox_NoPermission(TITLE_NAME)
               GoTo BEFORE_EXIT
            End If
            Call bSetUI(mScreenMasterMode.Mode)
            sCode = Trim$(txtP126_DOC_NO.Text)
            If Not LoadData(ErrCode, "E", sCode, blnNotEditData) Then GoTo BEFORE_EXIT
            Call Chk_Enable_Master(ErrCode)
            Call CheckNotEditData(blnNotEditData)
         End If
      Else
         'SendKeys "{TAB}"
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_DOC_NO_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData(ByRef ErrCode As Long, ByVal sServiceType As String, sCode As String, ByRef blnNotEdit As Boolean) As Boolean
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim sMskDate As String
   Dim sTempDate1 As String
   Dim sTempDate2 As String
   Dim s As String
   Dim r As Long
   Dim i As Long
   Dim n As Long
   
   mFlagERNAMTChange = True
   mflagERNPerChange = True
   
   pInSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
   If sServiceType = "S" Then
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ID", sCode) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_DOC_NO", sCode) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_GetEQDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   s = gSaSc.SASDGetValue(pOutSASD, "RET_CODE")
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      ErrCode = RET_DATA_NOT_FOUND
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ พ.1-26"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      ErrCode = RET_INVALID_NOT_NULL
      s = gSaSc.SASDGetValue(pOutSASD, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   mP126DocInfo.P126_DOC_NO = gSaSc.SASDGetValue(pOutSASD, "P126_DOC_NO")
   mP126DocInfo.P126_ID = gSaSc.SASDGetValue(pOutSASD, "P126_ID")
   mP126DocInfo.DISPOSAL_ID = gSaSc.SASDGetValue(pOutSASD, "DISPOSAL_ID")
   mP126DocInfo.DOC_STATUS = gSaSc.SASDGetValue(pOutSASD, "DOC_STATUS")
   mP126DocInfo.PAY_STATUS = SASDGetValue(gSaSc, pOutSASD, "PAY_STATUS")
   
   mAccImplementFlag = IIf(SASDGetValue(gSaSc, pOutSASD, "ACC_IMPLEMENT_FLAG") = "Y", True, False)
   mRcpStatus = SASDGetValue(gSaSc, pOutSASD, "RCP_STATUS")
   
   Call txtP126_DOC_NO.SetTextWithOutChangeEvent(gSaSc.SASDGetValue(pOutSASD, "P126_DOC_NO"))
   s = gSaSc.SASDGetValue(pOutSASD, "DOC_STATUS")
   If s = "Y" Then
      blnNotEdit = True
   End If
   s = gSaSc.SASDGetValue(pOutSASD, "P126_DOC_DATE")
   If Len(s) Then
      MskDate(0).Text = ThaiDate(s, True)
   Else
      MskDate(0).Text = gConstMskDate
   End If
   Call txtDOC_NO.SetTextWithOutChangeEvent(gSaSc.SASDGetValue(pOutSASD, "DOC_NO"))
   txtBUDGET_YEAR.Text = gSaSc.SASDGetValue(pOutSASD, "BUDGET_YEAR")
   If Trim(gSaSc.SASDGetValue(pOutSASD, "DOC_DATE")) <> "" Then
      txtDOC_DATE.Text = ThaiDate(gSaSc.SASDGetValue(pOutSASD, "DOC_DATE"))
   End If
   txtBIDDER_NAME.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_NAME")
   txtBIDDER_ADDRESS.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_ADDRESS")
   
   If Trim(gSaSc.SASDGetValue(pOutSASD, "BIDDER_CARD_ID")) <> "" Then
      txtBIDDER_CARD_ID.Text = FormatCardId(gSaSc.SASDGetValue(pOutSASD, "BIDDER_CARD_ID"), False)
   Else
      txtBIDDER_CARD_ID.Text = gConstCardIDFormat
   End If
   txtBIDDER_COMPANY.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_COMPANY")
   txtBIDDER_COMP_NO.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_COMP_NO")
   txtREMARK.Text = gSaSc.SASDGetValue(pOutSASD, "REMARK")
   
   txtTOTAL_PRICE.tag = "*"
   out_AMT = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "TOTAL_PRICE")), 2, False)
   txtTOTAL_PRICE.Text = out_AMT
   txtTOTAL_PRICE.tag = ""
   

   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "BIDDER_CARD_ISSUE_DATE"))
   If sMskDate <> "" Then
      MskDate(13).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(13).Text = gConstMskDate
   End If
   txtBIDDER_ADDRESS.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_ADDRESS")
   txtBIDDER_NO.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_NO")
   
   txtBIDDER_MOO.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_MOO")
   
   txtBIDDER_BUILDING.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_BUILDING")
   txtBIDDER_ROAD.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_ROAD")
   txtBIDDER_SOI.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_SOI")
   txtBIDDER_TUMBON.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_TUMBON")
   txtBIDDER_AMPHUR.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_AMPHUR")
   
   Dim txt As String
   Dim Index As Long
   txt = Trim(gSaSc.SASDGetValue(pOutSASD, "BIDDER_PROVINCE"))
      For Index = 0 To cboConPrv.ListCount - 1
         If cboConPrv.List(Index) = txt Then
            cboConPrv.listindex = Index
         End If
      Next Index

   txtBIDDER_COMPANY.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_COMPANY")
   txtBIDDER_COMP_NO.Text = gSaSc.SASDGetValue(pOutSASD, "BIDDER_COMP_NO")
   txtREMARK.Text = gSaSc.SASDGetValue(pOutSASD, "REMARK")
   txtNOTE_WRITE_AT.Text = gSaSc.SASDGetValue(pOutSASD, "NOTE_WRITE_AT")
   
   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "NOTE_WRITE_DATE"))
   If sMskDate <> "" Then
      MskDate(2).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(2).Text = gConstMskDate
   End If
   
   SetPayType (Trim(gSaSc.SASDGetValue(pOutSASD, "NOTE_PAY_TYPE")))
   
   setDeny (Trim(gSaSc.SASDGetValue(pOutSASD, "DENY_ALL_FLAG")))
   
   If optpay(0).value Then
      txtNOTE_ERN_AMT.MaxValue = ToDbl(txtTOTAL_PRICE.Text)
   ElseIf optpay(1).value Then
      txtNOTE_ERN_AMT.MaxValue = ToDbl(txtTOTAL_PRICE.Text) - 0.01
   End If
   
   out_AMT = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "NOTE_ERN_PERCENT")), 2, False)
   txtNOTE_ERN_PERCENT.Text = out_AMT
   out_AMT = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "NOTE_ERN_AMT")), 2, False)
   txtNOTE_ERN_AMT.Text = out_AMT
   out_AMT = Format_Number(Trim$(gSaSc.SASDGetValue(pOutSASD, "NOTE_REMAIN_AMT")), 2, False)
   txtNOTE_REMAIN_AMT.Text = out_AMT
   
   txtAccDisPayDocNo.Text = SASDGetValue(gSaSc, pOutSASD, "ACC_DIS_PAY_DOC_NO")
   txtAccDisPayDate.Text = ThaiDate(SASDGetValue(gSaSc, pOutSASD, "ACC_DIS_PAY_DATE"))
   
   txtAccComDocNo.Text = SASDGetValue(gSaSc, pOutSASD, "ACC_COM_PAY_DOC_NO")
   txtAccComDate.Text = ThaiDate(SASDGetValue(gSaSc, pOutSASD, "ACC_COM_PAY_DATE"))
   
   cboAuditName.Text = gSaSc.SASDGetValue(pOutSASD, "P126_AUDIT_NAME")
   txtAuditPos.Text = gSaSc.SASDGetValue(pOutSASD, "P126_AUDIT_POS")
   
   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "P126_AUDIT_DATE"))
   If sMskDate <> "" Then
      MskDate(4).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(4).Text = gConstMskDate
   End If
   cboAccName.Text = gSaSc.SASDGetValue(pOutSASD, "P126_ACC_NAME")
   txtAccPos.Text = gSaSc.SASDGetValue(pOutSASD, "P126_ACC_POS")

   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "P126_ACC_DATE"))
   If sMskDate <> "" Then
      MskDate(5).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(5).Text = gConstMskDate
   End If
   cboSenderName.Text = gSaSc.SASDGetValue(pOutSASD, "P126_SENDER_NAME")
   txtSenderPos.Text = gSaSc.SASDGetValue(pOutSASD, "P126_SENDER_POS")

   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "P126_SENDER_DATE"))
   If sMskDate <> "" Then
      MskDate(6).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(6).Text = gConstMskDate
   End If
   cboStoreName.Text = gSaSc.SASDGetValue(pOutSASD, "P126_STORE_NAME")
   txtStorePos.Text = gSaSc.SASDGetValue(pOutSASD, "P126_STORE_POS")
 
   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "P126_STORE_DATE"))
   If sMskDate <> "" Then
      MskDate(7).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(7).Text = gConstMskDate
   End If
   cboH_StroeName.Text = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_STORE_NAME")
   txtH_StorePos.Text = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_STORE_POS")
   
   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_STORE_DATE"))
   If sMskDate <> "" Then
      MskDate(8).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(8).Text = gConstMskDate
   End If
   cboAppName.Text = gSaSc.SASDGetValue(pOutSASD, "P126_APPR_NAME")
   txtAppPos.Text = gSaSc.SASDGetValue(pOutSASD, "P126_APPR_POS")

   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "P126_APPR_DATE"))
   If sMskDate <> "" Then
      MskDate(9).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(9).Text = gConstMskDate
   End If
   cboH_OffName.Text = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_OFF_NAME")
   txtH_OffPos.Text = gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_OFF_POS")
   
   sMskDate = Trim(gSaSc.SASDGetValue(pOutSASD, "P126_HEAD_OFF_DATE"))
   If sMskDate <> "" Then
      MskDate(10).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(10).Text = gConstMskDate
   End If

   s = gSaSc.SASDGetValue(pOutSASD, "DISPOSAL_DATE")
   If Len(s) Then
      MskDate(1).Text = ThaiDate(s, True)
   Else
      MskDate(1).Text = gConstMskDate
   End If

   If MskDate(1).Text = gConstMskDate And gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
      If txtAccDisPayDate.Text <> "" And txtAccComDate.Text <> "" Then
         sTempDate1 = DateDMY2YMD(txtAccComDate.Text)
         sTempDate1 = Replace(sTempDate1, "-", "")
         
         sTempDate2 = DateDMY2YMD(txtAccDisPayDate.Text)
         sTempDate2 = Replace(sTempDate2, "-", "")
      
         If val(sTempDate2) > val(sTempDate1) Then
            MskDate(1).Text = txtAccDisPayDate.Text
         Else
            MskDate(1).Text = txtAccComDate.Text
         End If
      ElseIf txtAccDisPayDate.Text <> "" Then
         MskDate(1).Text = txtAccDisPayDate.Text
      ElseIf txtAccComDate.Text <> "" Then
         MskDate(1).Text = txtAccComDate.Text
      End If
   End If

   txtCreate_User.Text = gSaSc.SASDGetValue(pOutSASD, "CREATE_USER")
   txtCreate_DateTime.Text = ThaiDate(gSaSc.SASDGetValue(pOutSASD, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSaSc.SASDGetValue(pOutSASD, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(gSaSc.SASDGetValue(pOutSASD, "UPDATE_DATETIME"))
   
   mCArray.Clear
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   n = val(gSaSc.SASDGetValue(pOutSASD, "ROW_COUNT"))
   mDetailDeny = False
   mDetailNotDeny = False
   For i = 0 To n - 1
      pData(CONST_NO) = i + 1
      pData(CONST_DISPOSAL_D_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DISPOSAL_D_ID", i)
      pData(CONST_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DISPOSAL_ID", i)
      pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "APPROVE_ID", i)
      pData(CONST_TIMES_YEAR) = SASDGetValue_Array(gSaSc, pOutSASD, "TIMES_YEAR", i)
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_ID", i)
      pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NO", i))
      pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, pOutSASD, "DOH_NAME", i)
      pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "JN2_ID", i)
      pData(CONST_ESTIMATE_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "ESTIMATE_VALUE", i), 2, True)
      pData(CONST_PRESENT_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRESENT_VALUE", i), 2, True)
      pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_MIN", i), 2, True)
      pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_SALES", i), 2, True)
      pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, pOutSASD, "REMARK", i)
      
      If SASDGetValue_Array(gSaSc, pOutSASD, "FIX_PRICE_FLAG", i) = "" Then
         pData(CONST_FIX_PRICE_FLAG) = CONST_N
      Else
         pData(CONST_FIX_PRICE_FLAG) = Trim(SASDGetValue_Array(gSaSc, pOutSASD, "FIX_PRICE_FLAG", i))
      End If
      
      If SASDGetValue_Array(gSaSc, pOutSASD, "DENY_FLAG", i) = "" Then
         pData(CONST_DENY_FLAG) = CONST_N
      Else
         pData(CONST_DENY_FLAG) = Trim(SASDGetValue_Array(gSaSc, pOutSASD, "DENY_FLAG", i))
      End If

      If pData(CONST_DENY_FLAG) = CONST_Y Then
         mDetailDeny = True
      End If
      If pData(CONST_DENY_FLAG) = CONST_N Then
         mDetailNotDeny = True
      End If
   
      mCArray.Add pData
   Next
   mCGridEx.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   mFlagERNAMTChange = False
   mflagERNPerChange = False
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Chk_Enable_Master(ByVal ErrCode As Long)
   On Error GoTo ErrHandle
   If ErrCode = RET_DATA_NOT_FOUND Then
      cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
      cmdSavePayout.enabled = False
      cmdEdit.Visible = False: cmdEdit.enabled = False
      cmdDelete.Visible = False: cmdDelete.enabled = False
      cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
      cmdSave.Visible = False: cmdSave.enabled = False
      cmdCancel.Visible = False: cmdCancel.enabled = False
      cmdExit.Visible = True: cmdExit.enabled = True
      cmdConfirm.Visible = False: cmdConfirm.enabled = False
      cmdPrint.Visible = False: cmdPrint.enabled = False
      CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
      cmdSendPay.Visible = False: cmdSendPay.enabled = False
      cmdCancelSendPay.Visible = False: cmdCancelSendPay.enabled = False
      cmdCancelEqDisposalY.Visible = False: cmdCancelEqDisposalY.enabled = False
      cmdCancelEqDisposalN.Visible = False: cmdCancelEqDisposalN.enabled = False
   Else
      cmdSavePayout.enabled = cBoolTag(cmdSavePayout.tag)
      cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
      
      If mP126DocInfo.PAY_STATUS <> P126_PAY_STATUS_NOT_PAY Then
'            cmdEdit.Visible = True: cmdEdit.enabled = False
            cmdDelete.Visible = True: cmdDelete.enabled = False
      Else
'            cmdEdit.Visible = True: cmdEdit.enabled = cBoolTag(cmdEdit.tag)    'True
            cmdDelete.Visible = True: cmdDelete.enabled = cBoolTag(cmdDelete.tag)    ' True
      End If
      
      cmdEdit.Visible = True: cmdEdit.enabled = cBoolTag(cmdEdit.tag)    'True
      
      cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
      cmdSave.Visible = False: cmdSave.enabled = False
      cmdCancel.Visible = False: cmdCancel.enabled = False
      cmdExit.Visible = True: cmdExit.enabled = True
      cmdConfirm.Visible = True: cmdConfirm.enabled = cBoolTag(cmdConfirm.tag)     'True
      cmdPrint.Visible = True: cmdPrint.enabled = cBoolTag(cmdPrint.tag)    'True
      CmdCancel_Confirm.Visible = True: CmdCancel_Confirm.enabled = False
      cmdSendPay.Visible = True: cmdSendPay.enabled = cBoolTag(cmdSendPay.tag)
      cmdCancelSendPay.Visible = True: cmdCancelSendPay.enabled = cBoolTag(cmdCancelSendPay.tag)
      cmdCancelEqDisposalY.Visible = False: cmdCancelEqDisposalY.enabled = False
      cmdCancelEqDisposalN.Visible = False: cmdCancelEqDisposalN.enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub CheckNotEditData(ByVal blnEditData As Boolean)
   On Error GoTo ErrHandle
   If mP126DocInfo.DOC_STATUS = EQ_DISPOSAL_STATUS_OPEN Then 'เปิด
      cmdDelete.Visible = False: cmdDelete.enabled = False
      cmdConfirm.Visible = False: cmdConfirm.enabled = False
      CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
      cmdPrint.enabled = cBoolTag(cmdPrint.tag)
      cmdCancelEqDisposalY.Visible = False: cmdCancelEqDisposalY.enabled = False
      cmdCancelEqDisposalN.Visible = False: cmdCancelEqDisposalN.enabled = False
   ElseIf mP126DocInfo.DOC_STATUS = EQ_DISPOSAL_STATUS_COMFIRM Then  ' ปรับปรุง
      'Call GetResMsg(0, "เครื่องจักรกลถูกจำหน่ายเรียบร้อยแล้ว ไม่สามารถแก้ไขข้อมูลได้", , vbInformation, MSG_TITLE_INFORMATION)
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      cmdExit.enabled = True
      cmdConfirm.Visible = False
      cmdConfirm.enabled = False
      CmdCancel_Confirm.Visible = True
      CmdCancel_Confirm.enabled = cBoolTag(CmdCancel_Confirm.tag)     'True
      cmdPrint.enabled = cBoolTag(cmdPrint.tag)
      
      If mRcpStatus = "N" Then
         cmdCancelEqDisposalY.Visible = True
         cmdCancelEqDisposalY.enabled = cBoolTag(cmdCancelEqDisposalY.tag)
         cmdCancelEqDisposalN.Visible = False
         cmdCancelEqDisposalN.enabled = False
      End If
   ElseIf mP126DocInfo.DOC_STATUS = EQ_DISPOSAL_STATUS_CLOSE Then
      CmdCancel_Confirm.Visible = False
      CmdCancel_Confirm.enabled = False
      
      cmdConfirm.Visible = True
      If chkDenyFlag.value Then
         cmdConfirm.enabled = cBoolTag(cmdConfirm.tag) 'False
      Else
         cmdConfirm.enabled = cBoolTag(cmdConfirm.tag)
      End If
      
      If mDetailDeny Then
         cmdConfirm.enabled = cBoolTag(cmdConfirm.tag) 'False
      End If
      
      If mDetailNotDeny Then
         cmdConfirm.enabled = cBoolTag(cmdConfirm.tag)
      End If
      
      If mRcpStatus = "N" Then
         cmdCancelEqDisposalY.Visible = True
         cmdCancelEqDisposalY.enabled = cBoolTag(cmdCancelEqDisposalY.tag)
         cmdCancelEqDisposalN.Visible = False
         cmdCancelEqDisposalN.enabled = False
      End If
   ElseIf mP126DocInfo.DOC_STATUS = "X" Then
      If mRcpStatus = "N" Then
         cmdEdit.enabled = False
         cmdDelete.enabled = False
         cmdPrint.enabled = False
         cmdConfirm.enabled = False
         cmdSendPay.enabled = False
         
         cmdCancelEqDisposalY.Visible = False
         cmdCancelEqDisposalY.enabled = False
         cmdCancelEqDisposalN.Visible = True
         cmdCancelEqDisposalN.enabled = cBoolTag(cmdCancelEqDisposalN.tag)
      End If
   End If
   
   If (mAccImplementFlag) And (gCurrBudgetEquipType = "F") Then
      Select Case mP126DocInfo.PAY_STATUS
         Case P126_PAY_STATUS_NOT_PAY
            cmdSendPay.Visible = True
            cmdSendPay.enabled = cBoolTag(cmdSendPay.tag)
            cmdCancelSendPay.Visible = False
            cmdCancelSendPay.enabled = False
            
         Case P126_PAY_STATUS_SEND_PAY
            cmdSendPay.Visible = False
            cmdSendPay.enabled = False
            cmdCancelSendPay.Visible = True
            cmdCancelSendPay.enabled = cBoolTag(cmdCancelSendPay.tag)
            
         Case P126_PAY_STATUS_SOME_PAY, P126_PAY_STATUS_COMPLETE_PAY
            cmdSendPay.Visible = False
            cmdSendPay.enabled = False
            cmdCancelSendPay.Visible = True
            cmdCancelSendPay.enabled = False
            
      End Select
      
      If mP126DocInfo.DOC_STATUS = "X" And mRcpStatus = "N" Then
         cmdSendPay.enabled = False
      End If
   Else
      cmdSendPay.Visible = False
      cmdSendPay.enabled = False
      cmdCancelSendPay.Visible = False
      cmdCancelSendPay.enabled = False
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNotEditData")
   Err.Raise gErrhandler.LastErrNo, "CheckNotEditData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(MskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   MskDate(Index).SetFocus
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

Private Function ConfirmToDB(ByVal sServiceOpt As String, ByVal sMsg As String) As Boolean
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim s As String
   Dim z As String
   Dim r As Long
   
   pInSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", sServiceOpt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pInSASD, "P126_ID", mP126DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pInSASD, "DISPOSAL_ID", mP126DocInfo.DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pInSASD, "P126_DOC_DATE", DateDMY2YMD(MskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pInSASD, "DISPOSAL_DATE", DateDMY2YMD(MskDate(1).Text)) Then GoTo BEFORE_EXIT
   
   mServiceName = "E8_ConfEquipStatus"
   
   If Not CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSaSc, pOutSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   ConfirmToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call ClearP126DocInfo
   Call mCArray.Clear
   Call mCGridEx.Rebind
   Call txtP126_DOC_NO.SetTextWithOutChangeEvent("")
   mLock.UnlockUI
   If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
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
Private Sub ClearP126DocInfo()
   mP126DocInfo.P126_DOC_NO = ""
   mP126DocInfo.P126_ID = ""
   mP126DocInfo.DISPOSAL_ID = ""
   mP126DocInfo.DOC_STATUS = ""
   mP126DocInfo.PAY_STATUS = ""
End Sub

Private Function Delete_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim s As String
   Dim z As String
   Dim r As Long
   pInSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ID", mP126DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   mServiceName = "E8_DelEQDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSaSc, pOutSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   Delete_ToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function ShowPopUpDocNo() As Boolean
   On Error GoTo ErrHandle
   Dim FrmPopUp As frmEMSS841
   Set FrmPopUp = New frmEMSS841
   Dim tempDIS_ID As String
   Dim tempDOC_STATUS As String
   
   FrmPopUp.gDISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   Load FrmPopUp
   FrmPopUp.show vbModal
   tempDIS_ID = FrmPopUp.gDISPOSAL_ID
   tempDOC_STATUS = FrmPopUp.gDOC_STATUS
   Unload FrmPopUp
   
   If Not FrmPopUp.gConfirm Then
      GoTo BEFORE_EXIT
   End If
   
   If tempDOC_STATUS = CONST_DOC_STATUS_WITHDRAW_CODE Then
      Call GetResMsg(0, "เลขที่ประกาศขายนี้ไม่สามารถใช้งานได้ เนื่องจากเป็นสถานะยกเลิกประกาศขายทอดตลาด", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDocNoData("S", tempDIS_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   ShowPopUpDocNo = True
BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Function
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Function

Private Function ShowPopUpP126DocNo() As Boolean
   On Error GoTo ErrHandle
   Dim FrmPopUp As frmEMSS857
   Dim blnNotEditData As Boolean
   Dim ErrCode As Long
   Dim sP126Id As String
   Dim k As Long
   Set FrmPopUp = New frmEMSS857
   Load FrmPopUp
   FrmPopUp.show vbModal
   Unload FrmPopUp
   If FrmPopUp.DialogResult <> vbOK Then
      GoTo BEFORE_EXIT
   End If
   k = FrmPopUp.out_SELECTED_INDEX
   If k < 0 Then
      GoTo BEFORE_EXIT
   End If
   sP126Id = FrmPopUp.out_P126_ID(k)
   
   If Not LoadData(ErrCode, "S", sP126Id, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   Call CheckNotEditData(blnNotEditData)
   mLock.UnlockUI
   If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
   ShowPopUpP126DocNo = True
BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Function
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpP126DocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpP126DocNo", gErrhandler.LastErrMsg
End Function

Private Function LoadDocNoData(ByVal sServiceType As String, ByVal sCode As String) As Boolean
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim tempDOC_STATUS As String
   Dim sTemp As String
   Dim s As String
   Dim r As Long
   Dim i As Long
   Dim k As Long
   Dim n As Long
   pInSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If sServiceType = "S" Then
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT
      'sTemp = sCode
   Else
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
      'sTemp = sCode
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      'sTemp = gCurrBudgetEquipType
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
      'sTemp = gConstDISPOSAL_METHOD_ID_1
   End If
   mServiceName = "E8_GetEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   s = gSaSc.SASDGetValue(pOutSASD, RET_CODE)
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      s = gSaSc.SASDGetValue(pOutSASD, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   tempDOC_STATUS = SASDGetValue(gSaSc, pOutSASD, "DOC_STATUS")
   If sServiceType = "E" Then
      If tempDOC_STATUS = CONST_DOC_STATUS_WITHDRAW_CODE Then
         Call GetResMsg(0, "เลขที่ประกาศขายนี้ไม่สามารถใช้งานได้ เนื่องจากเป็นสถานะยกเลิกประกาศขายทอดตลาด", , vbExclamation, MSG_TITLE_EXCLAMATION)
         txtDOC_NO.Text = ""
         GoTo BEFORE_EXIT
      End If
   End If
   
   mP126DocInfo.DISPOSAL_ID = SASDGetValue(gSaSc, pOutSASD, "DISPOSAL_ID")
   

   
   Call txtDOC_NO.SetTextWithOutChangeEvent(SASDGetValue(gSaSc, pOutSASD, "DOC_NO"))
   txtBUDGET_YEAR.Text = SASDGetValue(gSaSc, pOutSASD, "BUDGET_YEAR")
   
   s = SASDGetValue(gSaSc, pOutSASD, "DOC_DATE")
   If Len(s) And Trim(s) <> "" Then
      txtDOC_DATE.Text = ThaiDate(s)
   Else
      txtDOC_DATE.Text = ""
   End If
   
   LoadDocNoData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDocNoData")
   Err.Raise gErrhandler.LastErrNo, "LoadDocNoData", gErrhandler.LastErrMsg
End Function

Private Function getPayType() As String
   If optpay(0).value Then
      getPayType = CONST_PAY_TYPE_C
   Else
      getPayType = CONST_PAY_TYPE_P
   End If
End Function

Private Sub SetPayType(ByVal value As String)
   If value = CONST_PAY_TYPE_C Then
      optpay(0).value = True
   Else
      optpay(1).value = True
   End If
End Sub

Private Sub setDeny(ByVal value As String)
   If value = "N" Then
      chkDenyFlag.value = 0
   Else
      chkDenyFlag.value = 1
   End If
End Sub

Private Function getDenyFlag() As String
   If chkDenyFlag.value = 0 Then
      getDenyFlag = "N"
   Else
      getDenyFlag = "Y"
   End If
End Function

Private Function Save_ToDB(ByVal fUpdate As Boolean) As Boolean
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim sMaskDate As String
   Dim sCardID As String
   Dim s As String
   Dim z As String
   Dim r As Long
   Dim i As Long
   Dim in_P126_DOC_DATE As String
   Dim in_DISPOSAL_DATE As String
   in_P126_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
   in_DISPOSAL_DATE = DateDMY2YMD(MskDate(1).Text)
   pInSASD = gSaSc.SASDAlloc
   mServiceName = mCArray.data(5 + 1, CONST_PRICE_SALES)
   If Not modUtil.SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_ID", mP126DocInfo.DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_DOC_NO", txtP126_DOC_NO.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_NAME", txtBIDDER_NAME.Text) Then GoTo BEFORE_EXIT
   
   sCardID = Replace(txtBIDDER_CARD_ID.Text, "-", "")
   sCardID = Replace(sCardID, "_", "")
   If Len(sCardID) = 13 Then
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_CARD_ID", sCardID) Then GoTo BEFORE_EXIT
   End If
   
   sMaskDate = ""
   If MskDate(13).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(13), "วันที่ออกบัตรประจำตัวประชาชนผู้ประมูล", True) Then
         sMaskDate = DateDMY2YMD(MskDate(13).Text)
      Else
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         MskDate(13).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_CARD_ISSUE_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_ADDRESS", txtBIDDER_ADDRESS.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_NO", txtBIDDER_NO.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_MOO", txtBIDDER_MOO.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_BUILDING", txtBIDDER_BUILDING.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_ROAD", txtBIDDER_ROAD.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_SOI", txtBIDDER_SOI.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_TUMBON", txtBIDDER_TUMBON.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_AMPHUR", txtBIDDER_AMPHUR.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_PROVINCE", cboConPrv.Text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_COMPANY", txtBIDDER_COMPANY.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BIDDER_COMP_NO", txtBIDDER_COMP_NO.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "REMARK", txtREMARK.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "TOTAL_PRICE", Format_Number(Trim$(txtTOTAL_PRICE.Text), 2, False)) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "NOTE_WRITE_AT", txtNOTE_WRITE_AT.Text) Then GoTo BEFORE_EXIT
   sMaskDate = ""
   If MskDate(2).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(2), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(2).Text)
      Else
         mLock.UnlockUI
         stbDetail.Selected(2) = True
         MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "NOTE_WRITE_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "NOTE_PAY_TYPE", getPayType()) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "NOTE_ERN_PERCENT", Format_Number(Trim$(txtNOTE_ERN_PERCENT.Text), 2, False)) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "NOTE_ERN_AMT", Format_Number(Trim$(txtNOTE_ERN_AMT.Text), 2, False)) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "NOTE_REMAIN_AMT", Format_Number(Trim$(txtNOTE_REMAIN_AMT.Text), 2, False)) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_AUDIT_NAME", cboAuditName.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_AUDIT_POS", txtAuditPos.Text) Then GoTo BEFORE_EXIT
   
   sMaskDate = ""
   If MskDate(4).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(4), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(4).Text)
      Else
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         MskDate(4).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_AUDIT_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ACC_NAME", cboAccName.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ACC_POS", txtAccPos.Text) Then GoTo BEFORE_EXIT
   
   sMaskDate = ""
   If MskDate(5).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(5), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(5).Text)
      Else
               mLock.UnlockUI
         stbDetail.Selected(3) = True
         MskDate(5).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ACC_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_SENDER_NAME", cboSenderName.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_SENDER_POS", txtSenderPos.Text) Then GoTo BEFORE_EXIT
   
   sMaskDate = ""
   If MskDate(6).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(6), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(6).Text)
      Else
                  mLock.UnlockUI
         stbDetail.Selected(3) = True
         MskDate(6).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_SENDER_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_STORE_NAME", cboStoreName.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_STORE_POS", txtStorePos.Text) Then GoTo BEFORE_EXIT
   
   sMaskDate = ""
   If MskDate(7).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(7), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(7).Text)
      Else
               mLock.UnlockUI
         stbDetail.Selected(3) = True
         MskDate(7).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_STORE_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_HEAD_STORE_NAME", cboH_StroeName.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_HEAD_STORE_POS", txtH_StorePos.Text) Then GoTo BEFORE_EXIT
   
   sMaskDate = ""
   If MskDate(8).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(8), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(8).Text)
      Else
               mLock.UnlockUI
         stbDetail.Selected(3) = True
         MskDate(8).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_HEAD_STORE_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_APPR_NAME", cboAppName.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_APPR_POS", txtAppPos.Text) Then GoTo BEFORE_EXIT
   
   sMaskDate = ""
   If MskDate(9).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(9), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(9).Text)
      Else
               mLock.UnlockUI
         stbDetail.Selected(3) = True
         MskDate(9).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_APPR_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_HEAD_OFF_NAME", cboH_OffName.Text) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_HEAD_OFF_POS", txtH_OffPos.Text) Then GoTo BEFORE_EXIT
   
   sMaskDate = ""
   If MskDate(10).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(10), "วันที่", True) Then
         sMaskDate = DateDMY2YMD(MskDate(10).Text)
      Else
               mLock.UnlockUI
         stbDetail.Selected(3) = True
         MskDate(10).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_HEAD_OFF_DATE", sMaskDate) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DENY_ALL_FLAG", getDenyFlag()) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "PAY_STATUS", getPayType) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 1
      If Not modUtil.SASDAddVar_Array(gSaSc, pInSASD, "DISPOSAL_D_ID", mCArray.data(i + 1, CONST_DISPOSAL_D_ID), i) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pInSASD, "PRICE_SALES", UnFormat_Number(mCArray.data(i + 1, CONST_PRICE_SALES)), i) Then GoTo BEFORE_EXIT
      'FIX_PRICE_FLAG / INSERT AND UPDATE'
      If Not modUtil.SASDAddVar_Array(gSaSc, pInSASD, "FIX_PRICE_FLAG", mCArray.data(i + 1, CONST_FIX_PRICE_FLAG), i) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pInSASD, "DENY_FLAG", mCArray.data(i + 1, CONST_DENY_FLAG), i) Then GoTo BEFORE_EXIT
   Next
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ROW_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   If fUpdate Then
      If Len(mP126DocInfo.P126_ID) > 0 Then
         If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_ID", mP126DocInfo.P126_ID) Then GoTo BEFORE_EXIT
         sMaskDate = mP126DocInfo.P126_ID
         mServiceName = "E8_UpdEQDisposal"
         If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
         If Not SASDShow_Return_Update(gSaSc, pOutSASD) Then
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      mServiceName = "E8_InsEQDisposal"
      If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, pOutSASD) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Save_ToDB = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "Save_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Save_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub Chk_Enable_Cmd_Detail()
On Error GoTo ErrHandle
   cmdAddDetail.enabled = True
   If grdEX.ItemCount > 0 Then
      txtDOC_NO.Locked = True
      txtDOC_NO.TabStop = False
      txtDOC_NO.BackColor = TEXTBOX_BACK_COLOR_DISABLED
      cmdFind(1).enabled = False
      cmdEditDetail.enabled = True
      cmdDeleteDetail.enabled = True

      If (mP126DocInfo.PAY_STATUS <> P126_PAY_STATUS_NOT_PAY And mP126DocInfo.PAY_STATUS <> "") Then
         cmdAddDetail.enabled = False
         cmdDeleteDetail.enabled = False

         chkSpecPrice.enabled = False
         Call chkSpecPrice_Click
      Else
         cmdAddDetail.enabled = True
         cmdDeleteDetail.enabled = True

         chkSpecPrice.enabled = True
         Call chkSpecPrice_Click
      End If
   Else
      txtDOC_NO.Locked = False
      txtDOC_NO.TabStop = True
      txtDOC_NO.BackColor = TEXTBOX_BACK_COLOR_ENABLED
      cmdFind(1).enabled = True
      cmdEditDetail.enabled = False
      cmdDeleteDetail.enabled = False

      chkSpecPrice.enabled = False
      Call chkSpecPrice_Click
   End If

   If (mP126DocInfo.PAY_STATUS <> P126_PAY_STATUS_NOT_PAY And mP126DocInfo.PAY_STATUS <> "") Then
      txtP126_DOC_NO.enabled = False
      MskDate(0).enabled = False
      cmdDate(0).enabled = False
      txtBIDDER_NAME.enabled = False
      txtBIDDER_NO.enabled = False
      txtBIDDER_MOO.enabled = False
      txtBIDDER_BUILDING.enabled = False
      txtBIDDER_SOI.enabled = False
      txtBIDDER_ROAD.enabled = False
      txtBIDDER_TUMBON.enabled = False
      txtBIDDER_AMPHUR.enabled = False
      txtTOTAL_PRICE.enabled = False
      txtNOTE_WRITE_AT.enabled = False
      MskDate(2).enabled = False
      cmdDate(2).enabled = False
      optpay(0).enabled = False
      optpay(1).enabled = False
      txtNOTE_ERN_PERCENT.enabled = False
      txtNOTE_ERN_AMT.enabled = False
    Else
      txtP126_DOC_NO.enabled = True
      MskDate(0).enabled = True
      cmdDate(0).enabled = True
      txtBIDDER_NAME.enabled = True
      txtBIDDER_NO.enabled = True
      txtBIDDER_MOO.enabled = True
      txtBIDDER_BUILDING.enabled = True
      txtBIDDER_SOI.enabled = True
      txtBIDDER_ROAD.enabled = True
      txtBIDDER_TUMBON.enabled = True
      txtBIDDER_AMPHUR.enabled = True
      txtTOTAL_PRICE.enabled = True
      txtNOTE_WRITE_AT.enabled = True
      MskDate(2).enabled = True
      cmdDate(2).enabled = True
      optpay(0).enabled = True
      optpay(1).enabled = True
      If optpay(1).value Then
         txtNOTE_ERN_PERCENT.enabled = True
         txtNOTE_ERN_AMT.enabled = True
      Else
         txtNOTE_ERN_AMT.enabled = True
      End If
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd_Detail")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd_Detail", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle
Dim sTemp As String
Dim sTempDate1 As String
Dim sTempDate2 As String
Dim sTempDisDate As String
Dim sTempBefDate As String
Dim dblTotalPrice As Double
Dim dblErnAmt As Double
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
'txtPredictPrice
   If Trim$(txtP126_DOC_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   If MskDate(0).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(0).enabled Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(MskDate(0), "วันที่ พ.1-26", True) Then
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
    End If
      
'      If Not Validate_Date_InBudgetYear(MskDate(0), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         MskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
   
    If MskDate(1).Text <> gConstMskDate Then
        If DateCompare(MskDate(0).Text, MskDate(1).Text) < 0 Then
           MsgBox "ข้อมูล" & Label15(0).Caption & " ต้องไม่มากกว่า " & lblDisposalDate.Caption & "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
           GoTo BEFORE_EXIT
        End If
    
    ElseIf txtAccComDate.Text <> "" Then
        If DateCompare(MskDate(0).Text, txtAccComDate.Text) < 0 Then
           MsgBox "ข้อมูล" & Label15(0).Caption & " ต้องไม่มากกว่า " & Label40.Caption & "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
           GoTo BEFORE_EXIT
        End If
    
    ElseIf txtAccDisPayDate.Text <> "" Then
        If DateCompare(MskDate(0).Text, txtAccDisPayDate.Text) < 0 Then
           MsgBox "ข้อมูล" & Label15(0).Caption & " ต้องไม่มากกว่า " & Label36.Caption & "โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
           GoTo BEFORE_EXIT
        End If
    End If
    
   If Trim$(txtDOC_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ประกาศ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDOC_NO.enabled Then txtDOC_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtDOC_DATE.Text = "" Then
      Call GetResMsg(0, "เลขที่ประกาศ " & txtDOC_NO.Text & " ยังไม่ระบุข้อมูลวันที่ปิดประกาศ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If txtDOC_DATE.Text <> "" Then
      sTempDisDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
      sTempBefDate = Replace(DateDMY2YMD(txtDOC_DATE.Text), "-", "")
      If val(sTempBefDate) > val(sTempDisDate) Then
         Call GetResMsg(0, "วันที่ พ.1-26 ต้องไม่น้อยกว่าวันที่ปิดประกาศ ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

'''' TAB SELECT 0
   If Trim$(txtBIDDER_NAME.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ประมูลได้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If txtBIDDER_NAME.Visible And txtBIDDER_NAME.enabled Then txtBIDDER_NAME.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If Not modUtil.Validate_MskCardId(txtBIDDER_CARD_ID, True, Label20.Caption) Then
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      txtBIDDER_CARD_ID.SetFocus
      GoTo BEFORE_EXIT
   End If

   If MskDate(13) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(13), "วันที่ออกบัตร", False) Then
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         If MskDate(13).enabled Then MskDate(13).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtTOTAL_PRICE.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ยอดขายรวม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If txtTOTAL_PRICE.Visible And txtTOTAL_PRICE.enabled Then txtTOTAL_PRICE.SetFocus
      GoTo BEFORE_EXIT
   End If
   
      If val(UnFormat_Number(txtTOTAL_PRICE.Text)) = 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดขายรวม", " ต้องมีค่ามากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         If txtTOTAL_PRICE.Visible And txtTOTAL_PRICE.enabled Then txtTOTAL_PRICE.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not CheckNumberFloating(txtTOTAL_PRICE.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดขายรวม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         If txtTOTAL_PRICE.Visible And txtTOTAL_PRICE.enabled Then txtTOTAL_PRICE.SetFocus
         GoTo BEFORE_EXIT
      End If
   

'      If Not Validate_Date_InBudgetYear(MskDate(1), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(0) = True
'         MskDate(1).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   
   
   ''' Validate Lenght
   If Not Len(txtP126_DOC_NO.Text) < 41 Then
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
         GoTo BEFORE_EXIT
   End If
   If Not Len(txtBIDDER_NAME.Text) < 101 Then
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         If txtBIDDER_NAME.enabled Then txtBIDDER_NAME.SetFocus
         GoTo BEFORE_EXIT
   End If

'   If Not Len(Trim(Replace(txtBIDDER_CARD_ID.Text, "-", ""))) <> 13 Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่บัตรประชาชน", "ต้องเป็นเลข 13 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         stbDetail.Selected(0) = True
'         If txtBIDDER_NAME.enabled Then txtBIDDER_NAME.SetFocus
'         GoTo BEFORE_EXIT
'   End If
   
   If Not Validate_Date(MskDate(1).Text, (gCurrBudgetEquipType = gBudgetType.Gov_Code), , lblDisposalDate.Caption) Then
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If MskDate(1).enabled Then MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Not Validate_Date(MskDate(1).Text, True, , "วันที่จำหน่าย") Then
'      mLock.UnlockUI
'      stbDetail.Selected(0) = True
'      If MskDate(1).enabled Then MskDate(1).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Not Validate_Date_InBudgetYear(MskDate(1).Text, txtBUDGET_YEAR.Text) Then
'      mLock.UnlockUI
'      stbDetail.Selected(0) = True
'      If MskDate(1).enabled Then MskDate(1).SetFocus
'      GoTo BEFORE_EXIT
'   End If
      
      
   If txtDOC_DATE.Text <> "" And MskDate(1).Text <> gConstMskDate Then
   
      sTempDate1 = DateDMY2YMD(MskDate(1).Text)
      sTempDate1 = Replace(sTempDate1, "-", "")
      
      sTempDate2 = DateDMY2YMD(MskDate(0).Text)
      sTempDate2 = Replace(sTempDate2, "-", "")
      If val(sTempDate2) > val(sTempDate1) Then
      
         If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
            Call GetResMsg(0, "วันที่จำหน่ายต้องไม่น้อยกว่าวันที่ พ.1-26", , vbExclamation, MSG_TITLE_EXCLAMATION)
         Else
            Call GetResMsg(0, "วันที่รับของ/รับเงินครบ ต้องไม่น้อยกว่าวันที่ พ.1-26", , vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         If MskDate(1).enabled Then MskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckDataInGrid Then GoTo BEFORE_EXIT
   
   If MskDate(2) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(2), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(2) = True
         If MskDate(2).enabled Then MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(2), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(2) = True
'         MskDate(2).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
   
   If Trim(cboAuditName.Text) <> "" Or Trim(txtAuditPos.Text) <> "" Or MskDate(4).Text <> gConstMskDate Then
      If Trim(cboAuditName.Text) = "" Or Trim(txtAuditPos.Text) = "" Or MskDate(4).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ตรวจทาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If cboAuditName.Text = "" Then
            If cboAuditName.enabled Then cboAuditName.SetFocus
         ElseIf txtAuditPos.Text = "" Then
            If txtAuditPos.enabled Then txtAuditPos.SetFocus
         ElseIf MskDate(4).Text = gConstMskDate Then
            If MskDate(4).enabled Then MskDate(4).SetFocus
         End If
               GoTo BEFORE_EXIT
      End If
   End If
   
   If MskDate(4) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(4), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If MskDate(4).enabled Then MskDate(4).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(4), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(3) = True
'         MskDate(4).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
   
   If Trim(cboAccName.Text) <> "" Or Trim(txtAccPos.Text) <> "" Or MskDate(5) <> gConstMskDate Then
      If Trim(cboAccName.Text) = "" Or Trim(txtAccPos.Text) = "" Or MskDate(5).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ลงบัญชีจ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If cboAccName.Text = "" Then
            If cboAccName.enabled Then cboAccName.SetFocus
         ElseIf txtAccPos.Text = "" Then
            If txtAccPos.enabled Then txtAccPos.SetFocus
         ElseIf MskDate(5).Text = gConstMskDate Then
            If MskDate(5).enabled Then MskDate(5).SetFocus
         End If
               GoTo BEFORE_EXIT
      End If
   End If
   
   If MskDate(5) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(5), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If MskDate(5).enabled Then MskDate(5).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(5), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(3) = True
'         MskDate(5).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
   
   If Trim(cboSenderName.Text) <> "" Or Trim(txtSenderPos.Text) <> "" Or MskDate(6) <> gConstMskDate Then
      If Trim(cboSenderName.Text) = "" Or Trim(txtSenderPos.Text) = "" Or MskDate(6).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ส่งมอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If cboSenderName.Text = "" Then
            If cboSenderName.enabled Then cboSenderName.SetFocus
         ElseIf txtSenderPos.Text = "" Then
            If txtSenderPos.enabled Then txtSenderPos.SetFocus
         ElseIf MskDate(6).Text = gConstMskDate Then
            If MskDate(6).enabled Then MskDate(6).SetFocus
         End If
               GoTo BEFORE_EXIT
      End If
   End If
   If MskDate(6) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(6), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If MskDate(6).enabled Then MskDate(6).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(6), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(3) = True
'         MskDate(6).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
   
   If Trim(cboStoreName.Text) <> "" Or Trim(txtStorePos.Text) <> "" Or MskDate(7) <> gConstMskDate Then
      If Trim(cboStoreName.Text) = "" Or Trim(txtStorePos.Text) = "" Or MskDate(7).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "เจ้าหน้าที่พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If cboStoreName.Text = "" Then
            If cboStoreName.enabled Then cboStoreName.SetFocus
         ElseIf txtStorePos.Text = "" Then
            If txtStorePos.enabled Then txtStorePos.SetFocus
         ElseIf MskDate(7).Text = gConstMskDate Then
            If MskDate(7).enabled Then MskDate(7).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If MskDate(7) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(7), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If MskDate(7).enabled Then MskDate(7).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(7), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(3) = True
'         MskDate(7).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If

   If Trim(cboH_StroeName.Text) <> "" Or Trim(txtH_StorePos.Text) <> "" Or MskDate(8) <> gConstMskDate Then
      If Trim(cboH_StroeName.Text) = "" Or Trim(txtH_StorePos.Text) = "" Or MskDate(8).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "หัวหน้าพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If cboH_StroeName.Text = "" Then
            If cboH_StroeName.enabled Then cboH_StroeName.SetFocus
         ElseIf txtH_StorePos.Text = "" Then
            If txtH_StorePos.enabled Then txtH_StorePos.SetFocus
         ElseIf MskDate(8).Text = gConstMskDate Then
            If MskDate(8).enabled Then MskDate(8).SetFocus
         End If
               GoTo BEFORE_EXIT
      End If
   End If
   If MskDate(8) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(8), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If MskDate(8).enabled Then MskDate(8).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(8), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(3) = True
'         MskDate(8).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
   
   If Trim(cboAppName.Text) <> "" Or Trim(txtAppPos.Text) <> "" Or MskDate(9) <> gConstMskDate Then
      If Trim(cboAppName.Text) = "" Or Trim(txtAppPos.Text) = "" Or MskDate(9).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ผู้อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If cboAppName.Text = "" Then
            If cboAppName.enabled Then cboAppName.SetFocus
         ElseIf txtAppPos.Text = "" Then
            If txtAppPos.enabled Then txtAppPos.SetFocus
         ElseIf MskDate(9).Text = gConstMskDate Then
            If MskDate(9).enabled Then MskDate(9).SetFocus
         End If
               GoTo BEFORE_EXIT
      End If
   End If
   
   If MskDate(9) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(9), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If MskDate(9).enabled Then MskDate(9).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(9), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(3) = True
'         MskDate(9).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
   
   If Trim(cboH_OffName.Text) <> "" Or Trim(cboH_OffName.Text) <> "" Or MskDate(10) <> gConstMskDate Then
      If Trim(cboH_OffName.Text) = "" Or Trim(cboH_OffName.Text) = "" Or MskDate(10).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "หัวหน้าหน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If cboH_OffName.Text = "" Then
            If cboH_OffName.enabled Then cboH_OffName.SetFocus
         ElseIf txtH_OffPos.Text = "" Then
            If txtH_OffPos.enabled Then txtH_OffPos.SetFocus
         ElseIf MskDate(10).Text = gConstMskDate Then
            If MskDate(10).enabled Then MskDate(10).SetFocus
         End If
               GoTo BEFORE_EXIT
      End If
   End If
   
   If MskDate(10) <> gConstMskDate Then
      If Not Validate_Date_MaskEd(MskDate(10), "วันที่", False) Then
         mLock.UnlockUI
         stbDetail.Selected(3) = True
         If MskDate(10).enabled Then MskDate(10).SetFocus
         GoTo BEFORE_EXIT
      End If
'      If Not Validate_Date_InBudgetYear(MskDate(10), txtBUDGET_YEAR.Text) Then
'         mLock.UnlockUI
'         stbDetail.Selected(3) = True
'         MskDate(10).SetFocus
'         GoTo BEFORE_EXIT
'      End If
   End If
      
   If optpay(1).value = True Then
      If val(txtNOTE_ERN_PERCENT.Text) <= 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ร้อยละ ต้องมีค่ามากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(2) = True
         If txtNOTE_ERN_PERCENT.enabled Then txtNOTE_ERN_PERCENT.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      dblErnAmt = ToDbl(UnFormat_Number(txtNOTE_ERN_AMT.Text))
      dblTotalPrice = ToDbl(UnFormat_Number(txtTOTAL_PRICE.Text))
      
      If dblErnAmt > dblTotalPrice Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน ต้องไม่เกินยอดรวม "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(2) = True
         If txtNOTE_REMAIN_AMT.enabled Then txtNOTE_REMAIN_AMT.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      
   End If
   
   Call cls.AddCombo(cboAccName)
   Call cls.AddCombo(cboAppName)
   Call cls.AddCombo(cboAuditName)
   Call cls.AddCombo(cboH_OffName)
   Call cls.AddCombo(cboH_StroeName)
   Call cls.AddCombo(cboSenderName)
   Call cls.AddCombo(cboStoreName)
   If Not cls.Validate Then
      Validate_Master = False
      GoTo BEFORE_EXIT
   End If
   
   Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function CheckDataInGrid() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim dblSum As Double
   Dim dblTotal As Double
   CheckDataInGrid = False
   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If
'   Call Calculate_Sum
   dblSum = 0
   dblTotal = val(UnFormat_Number(txtTOTAL_PRICE.Text))
   For i = 1 To mCArray.ItemCount
      If val(Format_Number(mCArray.data(i, CONST_PRICE_MIN), 2, False)) = 0 Then
         Call GetResMsg(0, "เครื่องจักรกลหมายเลข " & mCArray.data(i, CONST_DOH_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & _
                          "ราคาประเมินขั้นต่ำต้องมีค่ามากกว่า 0", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
         grdEX.Row = i
         GoTo BEFORE_EXIT
      End If
   
      If val(Format_Number(mCArray.data(i, CONST_PRICE_SALES), 2, False)) < val(Format_Number(mCArray.data(i, CONST_PRICE_MIN), 2, False)) Then
         Call GetResMsg(0, "เครื่องจักรกลหมายเลข " & mCArray.data(i, CONST_DOH_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาขายมีค่าน้อยกว่าราคาประเมินขั้นต่ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
         grdEX.Row = i
         GoTo BEFORE_EXIT
      End If
      
      dblSum = dblSum + val(Format_Number(mCArray.data(i, CONST_PRICE_SALES), 2, False))
      If modUtil.CompareDouble(dblSum, dblTotal, GREATER) Then
         dblSum = dblSum - val(Format_Number(mCArray.data(i, CONST_PRICE_SALES), 2, False))
         Call GetResMsg(0, "เครื่องจักรกลหมายเลข " & mCArray.data(i, CONST_DOH_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาขายรวมมีค่ามากกว่ายอดขายรวม กรุณาปรับปรุงข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
         grdEX.Row = i
         GoTo BEFORE_EXIT
      ElseIf (modUtil.CompareDouble(dblSum, dblTotal, LESSER)) And i = (mCArray.ItemCount) Then
         dblSum = dblSum - val(Format_Number(mCArray.data(i, CONST_PRICE_SALES), 2, False))
         Call GetResMsg(0, "เครื่องจักรกลหมายเลข " & mCArray.data(i, CONST_DOH_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาขายรวมมีค่าน้อยกว่ายอดขายรวม กรุณาปรับปรุงข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
         grdEX.Row = i
         GoTo BEFORE_EXIT
      End If
   Next

   
   CheckDataInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Sub Calculate_Sum()
   On Error GoTo ErrHandle
   Dim i As Long
   Dim dblSum As Double
   Dim dblPrice As Double
   Dim dblPerSent As Double
   Dim dblTotal As Double
   For i = 1 To mCArray.ItemCount
      dblSum = dblSum + val(Format_Number(mCArray.data(i, CONST_PRICE_MIN), 2, False))
   Next
   For i = 1 To mCArray.ItemCount
      If dblSum <> 0 Then
         dblPrice = val(Format_Number(mCArray.data(i, CONST_PRICE_MIN), 2, False))
         dblPerSent = (dblPrice * 100) / dblSum
         dblTotal = val(Format_Number(txtTOTAL_PRICE.Text, 2, False))
         dblPrice = (dblTotal * dblPerSent) / 100
         mCArray.data(i, CONST_PRICE_SALES) = Format_Number(dblPrice, 2, True)
       Else
         mCArray.data(i, CONST_PRICE_SALES) = "0.00"
       End If
   Next
   mCGridEx.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Sum")
   Err.Raise gErrhandler.LastErrNo, "Calculate_Sum", gErrhandler.LastErrMsg
End Sub

Private Function ShowPopupDetail() As Boolean
   On Error GoTo ErrHandle
   Dim FrmPopUp As frmEMSS856
   Dim i As Long
   Dim k As Long
   Set FrmPopUp = New frmEMSS856
   Load FrmPopUp
   If Not FrmPopUp.LoadData("S", mP126DocInfo.DISPOSAL_ID) Then
      Unload FrmPopUp
      GoTo BEFORE_EXIT
   End If
   Call FrmPopUp.show(vbModal)
   Unload FrmPopUp
   If FrmPopUp.DialogResult <> vbOK Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To FrmPopUp.ItemCount - 1
      If FrmPopUp.isChecked(i) Then
            If val(FrmPopUp.gBUDGET_YEAR(i)) > val(txtBUDGET_YEAR.Text) Then
               Call GetResMsg(0, "ไม่สามารถเพิ่มรายการอนุมัติจำหน่ายเครื่องจักรกลที่มีปีงบประมาณ มากกว่า ปีงบประมาณที่จัดทำเอกสารได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
      End If
   Next
   
   k = 0
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   For i = 0 To FrmPopUp.ItemCount - 1
      If FrmPopUp.isChecked(i) Then
         If Not CheckDetailExist(FrmPopUp.DISPOSAL_D_ID(i)) Then
            k = k + 1
            pData(CONST_NO) = mCArray.ItemCount + 1
            pData(CONST_DISPOSAL_D_ID) = FrmPopUp.DISPOSAL_D_ID(i)
            pData(CONST_DISPOSAL_ID) = FrmPopUp.DISPOSAL_ID(i)
            pData(CONST_APPROVE_ID) = FrmPopUp.APPROVE_ID(i)
            pData(CONST_TIMES_YEAR) = FrmPopUp.TIMES_YEAR(i)
            pData(CONST_DOH_ID) = FrmPopUp.DOH_ID(i)
            pData(CONST_DOH_NO) = FrmPopUp.DOH_NO(i)
            pData(CONST_DOH_NAME) = FrmPopUp.DOH_NAME(i)
            pData(CONST_JN2_ID) = FrmPopUp.JN2_ID(i)
            pData(CONST_ESTIMATE_VALUE) = Format_Number(FrmPopUp.ESTIMATE_VALUE(i), 2, True)
            pData(CONST_PRESENT_VALUE) = Format_Number(FrmPopUp.PRESENT_VALUE(i), 2, True)
            pData(CONST_PRICE_MIN) = Format_Number(FrmPopUp.PRICE_MIN(i), 2, True)
            pData(CONST_PRICE_SALES) = Format_Number(FrmPopUp.PRICE_SALES(i), 2, True)
            pData(CONST_REMARK) = FrmPopUp.Remark(i)
            pData(CONST_FIX_PRICE_FLAG) = FrmPopUp.FIX_PRICE_FLAG(i)
            pData(CONST_DENY_FLAG) = FrmPopUp.DENY_FLAG(i)
            mCArray.Add pData
         End If
      End If
   Next
   If k > 0 Then
      Call CalculateAveragePriceSales
      mCGridEx.Rebind
      Chk_Enable_Cmd_Detail
   End If
   ShowPopupDetail = True
BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Function
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupDetail")
   Err.Raise gErrhandler.LastErrNo, "ShowPopupDetail", gErrhandler.LastErrMsg
End Function

Private Function CheckDetailExist(ByVal DISPOSAL_D_ID As String) As Boolean
   Dim s As String
   Dim i As Long
   For i = 0 To mCArray.ItemCount - 1
      s = mCArray.data(i + 1, CONST_DISPOSAL_D_ID)
      If s = DISPOSAL_D_ID Then
         CheckDetailExist = True
         Exit For
      End If
   Next
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ShowPopUpP126DocNo
   mLock.UnlockUI
   If txtP126_DOC_NO.enabled Then txtP126_DOC_NO.SetFocus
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

Private Sub txtTOTAL_PRICE_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtTOTAL_PRICE.tag = "*" Then Exit Sub
   Call CalculateAveragePriceSales

   If optpay(0).value Then
      txtNOTE_ERN_PERCENT.Text = ""
      txtNOTE_REMAIN_AMT.Text = ""
      txtNOTE_ERN_AMT.Text = txtTOTAL_PRICE.Text
      txtNOTE_ERN_AMT.MaxValue = ToDbl(txtTOTAL_PRICE.Text)
   ElseIf optpay(1).value Then
      txtNOTE_REMAIN_AMT.Text = txtTOTAL_PRICE.Text
      txtNOTE_ERN_PERCENT.Text = 0
      txtNOTE_ERN_AMT.Text = 0
      txtNOTE_ERN_AMT.MaxValue = ToDbl(txtTOTAL_PRICE.Text) - 0.01
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTOTAL_PRICE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNOTE_ERN_PERCENT_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim dblTotalPrice As Double
   Dim dblPercent As Double
   Dim dblErnAmt As Double
   Dim dblRemainAmt As Double
   mflagERNPerChange = True
   If Not mFlagERNAMTChange Then
      dblPercent = val(UnFormat_Number(txtNOTE_ERN_PERCENT.Text))
      If dblPercent > 100 And dblPercent < 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, " ร้อยละมีค่ามากกว่า 0 แต่ไม่เกิน 100"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         txtNOTE_ERN_PERCENT.SetFocus
      Else
         dblTotalPrice = val(UnFormat_Number(txtTOTAL_PRICE.Text))
         dblErnAmt = (dblTotalPrice / 100) * dblPercent
         txtNOTE_ERN_AMT.Text = Format$(dblErnAmt, "#,##0.00")
         
         dblRemainAmt = dblTotalPrice - dblErnAmt
         txtNOTE_REMAIN_AMT.Text = Format$(dblRemainAmt, "#,##0.00")
      End If
   End If
   mflagERNPerChange = False
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   mflagERNPerChange = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtNOTE_ERN_PERCENT_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CalculateAveragePriceSales()
   On Error GoTo ErrHandle
   Dim dblTotal As Double
   Dim dblSumPriceMin As Double
   Dim dblPriceMin As Double
   Dim dblPriceSales As Double
   Dim i As Long
   Dim sFlag As Boolean
   Dim lastNFlag As Long
   Dim dblLastSumPrice As Double
   If mCArray.ItemCount > 0 Then
      dblTotal = val(UnFormat_Number(txtTOTAL_PRICE.Text))
      sFlag = False
      dblSumPriceMin = 0
      For i = 0 To mCArray.ItemCount - 1
         If (mCArray.data(i + 1, CONST_FIX_PRICE_FLAG)) = CONST_Y Then
            If val(UnFormat_Number(mCArray.data(i + 1, CONST_PRICE_SALES))) > dblTotal Then
'               Call GetResMsg(0, GetMsg(Missing_Data, " กำหนดราคาขายไม่ถูกต้อง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'               grdEX.Row = i + 1
'               sFlag = False
'               GoTo BEFORE_EXIT
            Else
               dblTotal = dblTotal - val(UnFormat_Number(mCArray.data(i + 1, CONST_PRICE_SALES)))
            End If
         Else
            dblPriceMin = val(UnFormat_Number(mCArray.data(i + 1, CONST_PRICE_MIN)))
            dblSumPriceMin = dblSumPriceMin + dblPriceMin
            lastNFlag = i
         End If
      Next
      
      dblLastSumPrice = 0
      For i = 0 To mCArray.ItemCount - 1
         dblPriceSales = 0
         If (mCArray.data(i + 1, CONST_FIX_PRICE_FLAG)) = CONST_N Then
            If dblTotal > 0 And dblSumPriceMin > 0 Then
               dblPriceMin = val(UnFormat_Number(mCArray.data(i + 1, CONST_PRICE_MIN)))
               dblPriceSales = dblPriceMin * (dblTotal / dblSumPriceMin)
               
               'PENG 7 DEC 2010 น่าจะมีวิธีที่ดีกว่านี้
               dblLastSumPrice = dblLastSumPrice + val(UnFormat_Number(Format$(dblPriceSales, "#,##0.00")))
               If dblLastSumPrice > dblTotal Then
                  dblLastSumPrice = dblLastSumPrice - dblPriceSales
                  dblPriceSales = dblTotal - dblLastSumPrice
               ElseIf i = lastNFlag Then
                  If dblLastSumPrice < dblTotal Then
                     dblPriceSales = dblPriceSales + (dblTotal - dblLastSumPrice)
                  End If
               End If
            End If
            mCArray.data(i + 1, CONST_PRICE_SALES) = Format$(dblPriceSales, "#,##0.00")
         Else
            dblPriceSales = val(UnFormat_Number(mCArray.data(i + 1, CONST_PRICE_SALES)))
            mCArray.data(i + 1, CONST_PRICE_SALES) = Format$(dblPriceSales, "#,##0.00")
         End If
    
      Next
   End If
   sFlag = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateAveragePriceSales")
   Err.Raise gErrhandler.LastErrNo, "CalculateAveragePriceSales", gErrhandler.LastErrMsg
End Sub

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim pData(CONST_COL_COUNT - 1) As String
   pData(CONST_PRICE_SALES) = Trim$(txtPredictPrice.Text)
   If chkSpecPrice.value = 1 Then
      pData(CONST_FIX_PRICE_FLAG) = CONST_Y
   Else
      pData(CONST_FIX_PRICE_FLAG) = CONST_N
   End If
   
   If chkReceiveObj.value = 1 Then
      pData(CONST_DENY_FLAG) = CONST_Y
   Else
      pData(CONST_DENY_FLAG) = CONST_N
   End If
   
   If blnAdd Then
      pData(CONST_NO) = grdEX.ItemCount + 1
      pData(CONST_DISPOSAL_D_ID) = ""
      pData(CONST_DISPOSAL_ID) = ""
      mCArray.Add pData
      mCGridEx.Rebind
      grdEX.Row = grdEX.ItemCount
   Else
      iRow = grdEX.RowIndex(grdEX.Row)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FIX_PRICE_FLAG) = pData(CONST_FIX_PRICE_FLAG)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_SALES) = pData(CONST_PRICE_SALES)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DENY_FLAG) = pData(CONST_DENY_FLAG)
      mCGridEx.Rebind
      grdEX.Row = iRow
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
   On Error GoTo ErrHandle
   Dim sTemp As String
   If mCArray.ItemCount > 0 Then
      sTemp = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_SALES))
      txtPredictPrice.Text = sTemp
      
      If mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FIX_PRICE_FLAG) = CONST_N Then
         chkSpecPrice.value = 0
      Else
         chkSpecPrice.value = 1
      End If
      
       If mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DENY_FLAG) = CONST_N Then
         chkReceiveObj.value = 0
      Else
         chkReceiveObj.value = 1
      End If
   Else
      Call ClearData_Detail
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub
Private Sub ClearData_Detail()
   On Error GoTo ErrHandle
   chkSpecPrice.value = 0
   txtPredictPrice.Text = ""
   chkReceiveObj.value = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Function ApprEqDispAcc() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim strServiceOption As String
   Dim strP126ID As String

   ApprEqDispAcc = False
   
   strServiceName = "E8_ApprEqDispAcc"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   strServiceOption = mServiceOption
   strP126ID = mP126DocInfo.P126_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "P126_ID", strP126ID) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ApprEqDispAcc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprEqDispAcc")
   Err.Raise gErrhandler.LastErrNo, "ApprEqDispAcc", gErrhandler.LastErrMsg
End Function

Private Function CancelEquipDisposal(pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim strServiceOption As String
   Dim strOrgID As String
   Dim strP126ID As String

   CancelEquipDisposal = False
   
   strServiceName = "E8_CancelEqDisposal"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   strServiceOption = pServiceOption
   strOrgID = gUser.ORG_ID
   strP126ID = mP126DocInfo.P126_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "P126_ID", strP126ID) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelEquipDisposal = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelEquipDisposal")
   Err.Raise gErrhandler.LastErrNo, "CancelEquipDisposal", gErrhandler.LastErrMsg
End Function
