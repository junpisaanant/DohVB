VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS302 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   7860
      TabIndex        =   84
      Top             =   6740
      Width           =   1995
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2250
      TabIndex        =   83
      Top             =   6740
      Width           =   1065
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   39
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์แบบแนบฎีกาฯ"
      Height          =   375
      Left            =   4740
      TabIndex        =   38
      Top             =   6740
      Width           =   1695
   End
   Begin VB.CommandButton cmdOpenForm364 
      Caption         =   "ติดตามรายการ"
      Height          =   375
      Left            =   6480
      TabIndex        =   42
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1140
      TabIndex        =   36
      Top             =   6740
      Width           =   1065
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   35
      Top             =   6740
      Width           =   1065
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   43
      Top             =   -90
      Width           =   11715
      Begin EMS.ComboSelect cboCreateName 
         Height          =   315
         Left            =   2640
         TabIndex        =   18
         Top             =   3600
         Width           =   4035
         _ExtentX        =   7117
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
      Begin EMS.SmartTextBox txtReason 
         Height          =   495
         Left            =   1770
         TabIndex        =   29
         Top             =   5700
         Width           =   2700
         _ExtentX        =   4763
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
      Begin VB.CheckBox chkCancel 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยกเลิกเนื่องจาก"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   330
         TabIndex        =   28
         Top             =   5700
         Width           =   1455
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้อมูลการหักเงิน"
         Height          =   2355
         Left            =   4560
         TabIndex        =   66
         Top             =   3960
         Width           =   3285
         Begin GridEX20.GridEX GridEX1 
            Height          =   1515
            Left            =   120
            TabIndex        =   67
            Top             =   210
            Width           =   3090
            _ExtentX        =   5450
            _ExtentY        =   2672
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
            FormatStyle(1)  =   "frmACCS302.frx":0000
            FormatStyle(2)  =   "frmACCS302.frx":015C
            FormatStyle(3)  =   "frmACCS302.frx":020C
            FormatStyle(4)  =   "frmACCS302.frx":02C0
            FormatStyle(5)  =   "frmACCS302.frx":0398
            FormatStyle(6)  =   "frmACCS302.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmACCS302.frx":0530
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "** สำหรับหน่วยงานภูมิภาค                     รหัสบัญชี GFMIS หมายถึง 2111020102"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   90
            TabIndex        =   78
            Top             =   1770
            Width           =   3135
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รวมจำนวนเงิน"
         Height          =   2355
         Left            =   7935
         TabIndex        =   59
         Top             =   3960
         Width           =   3615
         Begin EMS.SmartTextBox txtTotalAmt 
            Height          =   315
            Left            =   1830
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   150
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtVat 
            Height          =   315
            Left            =   1830
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   510
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtTax 
            Height          =   315
            Left            =   1830
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   1230
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtFine 
            Height          =   315
            Left            =   1830
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   1590
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtReqAmt 
            Height          =   315
            Left            =   1830
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   1950
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtExcVatAmt 
            Height          =   315
            Left            =   1830
            TabIndex        =   81
            TabStop         =   0   'False
            Top             =   870
            Width           =   1455
            _ExtentX        =   2566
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
         Begin VB.Label lblExcVatAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "มูลค่าสินค้าหรือบริการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   210
            TabIndex        =   82
            Top             =   930
            Width           =   1545
         End
         Begin VB.Label lblReqAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินขอเบิก "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   65
            Top             =   2010
            Width           =   1365
         End
         Begin VB.Label lblFine 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าปรับหักผลักส่ง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   64
            Top             =   1650
            Width           =   1365
         End
         Begin VB.Label lblTax 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ภาษีหัก ณ ที่จ่าย "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   510
            TabIndex        =   63
            Top             =   1290
            Width           =   1275
         End
         Begin VB.Label lblVat 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ภาษีมูลค่าเพิ่ม "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   62
            Top             =   570
            Width           =   1155
         End
         Begin VB.Label lblDocAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   810
            TabIndex        =   61
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   50
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   51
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   52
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
            TabIndex        =   53
            TabStop         =   0   'False
            Top             =   150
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   54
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
            TabIndex        =   58
            Top             =   180
            Width           =   555
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   57
            Top             =   180
            Width           =   855
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   56
            Top             =   180
            Width           =   915
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   55
            Top             =   180
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1755
         Left            =   120
         TabIndex        =   44
         Top             =   150
         Width           =   11535
         Begin VB.Frame fraType 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame6"
            Height          =   405
            Left            =   -60
            TabIndex        =   72
            Top             =   900
            Width           =   4485
            Begin VB.OptionButton optType1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เบิกจ่ายตรงฯ"
               Height          =   375
               Left            =   915
               TabIndex        =   7
               Top             =   30
               Value           =   -1  'True
               Width           =   1815
            End
            Begin VB.OptionButton optType2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เบิกจ่ายผ่านฯ"
               Height          =   195
               Left            =   2925
               TabIndex        =   8
               Top             =   120
               Width           =   1305
            End
            Begin VB.Label lblType 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               Caption         =   "ประเภท"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   60
               TabIndex        =   73
               Top             =   90
               Width           =   735
            End
         End
         Begin VB.Frame Frame8 
            BackColor       =   &H00FFFFFF&
            Height          =   1335
            Left            =   8220
            TabIndex        =   76
            Top             =   -30
            Width           =   3255
            Begin VB.CommandButton cmdSearchReq 
               Caption         =   "..."
               Height          =   315
               Left            =   2730
               TabIndex        =   23
               Top             =   900
               Width           =   375
            End
            Begin VB.OptionButton optNewRefReq 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เบิกครั้งใหม่อ้างอิงฏีกา"
               Height          =   405
               Left            =   90
               TabIndex        =   21
               Top             =   480
               Width           =   2355
            End
            Begin VB.OptionButton optFirstTime 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เบิกครั้งแรก"
               Height          =   375
               Left            =   90
               TabIndex        =   20
               Top             =   150
               Value           =   -1  'True
               Width           =   2325
            End
            Begin EMS.SmartTextBox txtRefReq 
               Height          =   315
               Left            =   870
               TabIndex        =   22
               TabStop         =   0   'False
               Top             =   900
               Width           =   1785
               _ExtentX        =   3149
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
            Begin VB.Label lblReqRef 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "อ้างอิงฎีกา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   150
               TabIndex        =   77
               Top             =   960
               Width           =   690
            End
         End
         Begin VB.Frame fraRef 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   555
            Left            =   60
            TabIndex        =   74
            Top             =   1170
            Width           =   11415
            Begin VB.CommandButton cmdP128 
               Caption         =   "..."
               Height          =   315
               Left            =   3900
               TabIndex        =   11
               Top             =   210
               Width           =   375
            End
            Begin VB.CommandButton cmdRefund 
               Caption         =   "..."
               Height          =   315
               Left            =   10860
               TabIndex        =   17
               Top             =   210
               Width           =   375
            End
            Begin VB.CommandButton cmdPay 
               Caption         =   "..."
               Height          =   315
               Left            =   7050
               TabIndex        =   14
               Top             =   210
               Width           =   375
            End
            Begin VB.OptionButton optRefund 
               BackColor       =   &H00FFFFFF&
               Caption         =   "บันทึกขอถอนคืนเงิน"
               Height          =   195
               Left            =   7620
               TabIndex        =   15
               Top             =   300
               Width           =   1725
            End
            Begin VB.OptionButton optPay 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ใบสำคัญจ่าย"
               Height          =   195
               Left            =   4350
               TabIndex        =   12
               Top             =   270
               Width           =   1185
            End
            Begin VB.OptionButton optP128 
               BackColor       =   &H00FFFFFF&
               Caption         =   "พ.1-28 / สัญญา"
               Height          =   375
               Left            =   795
               TabIndex        =   9
               Top             =   180
               Value           =   -1  'True
               Width           =   1395
            End
            Begin EMS.SmartTextBox txtPay 
               Height          =   315
               Left            =   5550
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   210
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   999999999.99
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
            Begin EMS.SmartTextBox txtRefund 
               Height          =   315
               Left            =   9360
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   210
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtP128 
               Height          =   315
               Left            =   2190
               TabIndex        =   10
               TabStop         =   0   'False
               Top             =   210
               Width           =   1635
               _ExtentX        =   2884
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               MaxValue        =   20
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
            Begin VB.Label lblRef 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "อ้างอิง"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   240
               TabIndex        =   75
               Top             =   240
               Width           =   405
            End
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   7680
            Picture         =   "frmACCS302.frx":0708
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   105
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   1620
            TabIndex        =   1
            Top             =   105
            Width           =   375
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Left            =   855
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   510
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   9999999999
            MaxLength       =   10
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
            Height          =   315
            Left            =   6510
            TabIndex        =   3
            Top             =   105
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2040
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   105
            Width           =   3510
            _ExtentX        =   6191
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
         Begin MSMask.MaskEdBox mskOrgId 
            Height          =   315
            Left            =   855
            TabIndex        =   0
            Top             =   105
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Enabled         =   0   'False
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRefOther 
            Height          =   315
            Left            =   3915
            TabIndex        =   6
            Top             =   510
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin VB.Label lblRefOther 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่อ้างอิงอื่น "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2865
            TabIndex        =   49
            Top             =   570
            Width           =   1020
         End
         Begin VB.Label lblReqDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ขอเบิก "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   5385
            TabIndex        =   48
            Top             =   150
            Width           =   1110
         End
         Begin VB.Label lblReqNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ฎีกา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   -240
            TabIndex        =   47
            Top             =   570
            Width           =   975
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   15
            TabIndex        =   46
            Top             =   150
            Width           =   720
         End
         Begin VB.Label lblOther 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   " (กรณีค่าไฟฟ้า, ประปา, ไปรษณีย์)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5610
            TabIndex        =   45
            Top             =   570
            Width           =   2325
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   1605
         Left            =   150
         TabIndex        =   60
         Top             =   1950
         Width           =   11400
         _ExtentX        =   20108
         _ExtentY        =   2831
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
         FormatStyle(1)  =   "frmACCS302.frx":0E08
         FormatStyle(2)  =   "frmACCS302.frx":0F64
         FormatStyle(3)  =   "frmACCS302.frx":1014
         FormatStyle(4)  =   "frmACCS302.frx":10C8
         FormatStyle(5)  =   "frmACCS302.frx":11A0
         FormatStyle(6)  =   "frmACCS302.frx":1258
         ImageCount      =   0
         PrinterProperties=   "frmACCS302.frx":1338
      End
      Begin EMS.SmartTextBox txtLoadFileDate 
         Height          =   315
         Left            =   2655
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   4305
         Width           =   1815
         _ExtentX        =   3201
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
      Begin EMS.SmartTextBox txtSapR3 
         Height          =   315
         Left            =   2655
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   4650
         Width           =   1815
         _ExtentX        =   3201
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
      Begin EMS.SmartTextBox txtTranferDate 
         Height          =   315
         Left            =   2655
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   4995
         Width           =   1815
         _ExtentX        =   3201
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
      Begin EMS.SmartTextBox txtBankId 
         Height          =   315
         Left            =   2655
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   5355
         Width           =   1815
         _ExtentX        =   3201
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
      Begin EMS.SmartTextBox txtCreatePos 
         Height          =   315
         Left            =   7530
         TabIndex        =   19
         Top             =   3600
         Width           =   4035
         _ExtentX        =   7117
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6900
         TabIndex        =   80
         Top             =   3660
         Width           =   600
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้จัดทำ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1890
         TabIndex        =   79
         Top             =   3660
         Width           =   720
      End
      Begin VB.Label lblBankNO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่บัญชีเงินฝากธนาคาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   71
         Top             =   5415
         Width           =   1815
      End
      Begin VB.Label lblTransDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่โอนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   70
         Top             =   5055
         Width           =   1665
      End
      Begin VB.Label lblRefSAP 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขอ้างอิง SAP R/3"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   69
         Top             =   4695
         Width           =   1665
      End
      Begin VB.Label lblLoadFileDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ Load ไฟล์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   68
         Top             =   4365
         Width           =   1665
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3360
      TabIndex        =   37
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   41
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   40
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS302"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock                     As clsLockUI
Private Const MODULE_NAME As String = "frmACCS302"
Private Const SCREEN_ID As String = "ACCS302"
Private Const TITLE_NAME As String = "บันทึกข้อมูลการขอเบิกเงิน"
Private CountAct  As Long
Private Const CONST_A1_PV_TYPE    As Long = 4

Private Const REQ_REF_F128 As String = "1"
Private Const REQ_REF_VOUCHER As String = "2"
Private Const REQ_REF_WITHDRAW As String = "3"

Private Const CONST_FIRST_REQUEST As String = "Y"
Private Const CONST_NEW_REQUEST   As String = "N"

Private iMode  As Enum_ScrMode
Private mClsOrg   As clsOrg
Private editTaxFlag As Boolean

Private TotalDocAmt  As Double
Private TotalVatAmt  As Double
Private TotalExcVatAmt  As Double
Private TotalTaxAmt   As Double
Private TotalFineAmt  As Double
Private TotalReqAmt   As Double

Private sDOC_RECEIVE_DATE As String
Private sFIRST_TIME_FLAG  As String
Private sREF_REQ_ID  As String
Private sREF_REQ_TOTAL_TAX_AMT  As String
Private sREF_REQ_NO  As String
Private sReq_Type As String
Private sStatus  As String
Private sCQ_AVAILABLE_AMT As String
Private sREQ_REF  As String
Private sA1_PV_ID  As String
Private sTaxDocNo  As String
Private sRealF128No As String
Private sDebitReqType As String

Private Enum COl_OUTPUT2
   C_NO = 0
   C_REQ_NAME
   C_TOTAL_AMT
   C_VAT_AMT
   C_EXCLUDE_VAT_AMT
   C_TAX_AMT
   C_FINE_AMT
   C_REQ_AMT
   C_REQ_NO
   C_PAY_PERIOD_NO
   C_A1_PV_ID
   C_A2_WD_ID
   C_A1_F128_ID
   C_E6_F128_ID
   C_E10_F128_ID
   C_E11_F128_1_ID
   C_F128_NO
   C_PV_NO
   C_WD_DOC_NO
   C_REQ_DATE
   C_REQ_OTH_NO
   C_LOADED_DATE
   C_SAP_R3_NO
   C_TRANSFERRED_DATE
   C_RECEIVE_BOOK_NO
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_TOTAL_DOC_AMT
   C_TOTAL_VAT_AMT
   C_TOTAL_TAX_AMT
   C_TOTAL_FINE_AMT
   C_TOTAL_REQ_AMT
   C_SELLER_RECEIPT_NO
   C_TAX_DOC_NO
   count
End Enum

Private Enum COL_DETAIL_GRID
   GFMIS_ACC_CODE = 0
   DEBIT_AMT
   GFMIS_ACC_ID
   count
End Enum

Private Enum TMP_COL
   C_DOC_DATE = 0
   C_DOC_NO
   C_REQ_NAME
   C_REQ_AMT
   C_VL_ID
   C_REF_TYPE
   C_REF_ID
   C_PAY_PERIOD_NO
   C_DEBIT_REQ_TYPE
   C_COUNT
End Enum

Private Enum COL
   C_SEQUENCE = 0
   C_REQ_NO
   C_REQ_DATE
   C_DOC_NO
   C_TOTAL_DOC_AMT
   C_TOTAL_REQ_AMT
   C_REQ_NAME
   C_LOADED_DATE
   C_SAP_R3_NO
   C_TRANSFERRED_DATE
   C_RECEIVE_BOOK_NO
   C_PV_TYPE
   C_REQ_ID
   C_REQ_PER_ID
   C_REMAIN_AMT
   C_REQ_REF
   
   C_COUNT
End Enum

'input สำหรับ A3_GetForRequest
'Private mREF_NO As String
Private mREF_ID             As String
Private mInputDate          As String
Private mPAY_PERIOD_NO      As String

'outPut สำหรับ A3_GetForRequest
Dim out1_REQ_NO()           As String
Dim out1_A1_F128_ID()       As String
Dim out1_E6_F128_ID()       As String
Dim out1_E10_F128_ID()      As String
Dim out1_E11_F128_1_ID() As String
Dim out1_A1_PV_ID()         As String
Dim out1_A2_WD_ID()         As String
Dim out1_REQ_NAME()         As String
Dim out1_TOTAL_AMT()        As String
Dim out1_VAT_AMT()          As String
Dim out1_TAX_AMT()          As String
Dim out1_FINE_AMT()         As String
Dim out1_REQ_AMT()          As String
Dim out1_PAY_PERIOD_NO()    As String

'input สำหรับ A3_GetRequest
Private mREQ_ID             As String

'input สำหรับ A3_InsRequest
Private mVL_ID              As String
Private mREQ_DATE           As String
Private mREQ_OTH_NO         As String
Private mFIRST_TIME_FLAG    As String
Private mREQ_TYPE           As String
Private mREQ_REF            As String
Private mTOTAL_DOC_AMT      As String
Private mTOTAL_VAT_AMT      As String
Private mTOTAL_TAX_AMT      As String
Private mTOTAL_FINE_AMT     As String
Private mTOTAL_REQ_AMT      As String
Private mTAX_RATE           As String
Private mUSER_NAME          As String

''รายละเอียดเอกสารในการขอเบิกเงิน
Private mREQ_DOC_CNT        As String
Private mNo                 As String
Private mDOC_AMT            As String
Private mVAT_AMT            As String
Private mTAX_AMT            As String
Private mFINE_AMT           As String
Private mREQ_AMT            As String
Private mRefReqNo           As String
Private mVlDocStatus        As String

'output สำหรับ A3_InsRequest

Private out_REQ_ID          As String
Private out_CREATE_USER     As String
Private out_CREATE_DATETIME As String
Private out_UPDATE_USER     As String
Private out_UPDATE_DATETIME As String

'input สำหรับ A3_UpdRequest
Private mStatus             As String
Private mREASON             As String

Private mRefNo As String
Private mSrhRefNo As String
Private mRefId As String
Private mA1PvId As String
Private mRefType As Integer

Private sCode               As String
Private sOrgName            As String

Private m_301_FLAG          As String
Private NewRequest_Flag     As Boolean
Private mCGridEXMain        As CGridEX
Private mCArrayMain         As CgrdArray
Private mCGridEXSub         As CGridEX
Private mCArraySub          As CgrdArray
Private CollectionForInsert As Collection
Private SubGridCollection   As Collection
Private engine              As String
Private blnEOF              As Boolean

Public Property Let P_VLID(value As String)
   On Error GoTo ErrHandle
   mVL_ID = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_p_VLID")
   Err.Raise gErrhandler.LastErrNo, "PropLet_p_VLID", gErrhandler.LastErrMsg
End Property

Public Property Let P_DOCDATE(value As String)
   On Error GoTo ErrHandle
   sDOC_RECEIVE_DATE = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_p_DOCDATE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_p_DOCDATE", gErrhandler.LastErrMsg
End Property

Public Property Let P_301_FLAG(value As String)
   On Error GoTo ErrHandle
   m_301_FLAG = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_p_301_FLAG")
   Err.Raise gErrhandler.LastErrNo, "PropLet_p_301_FLAG", gErrhandler.LastErrMsg
End Property

Public Property Let P_REFNO(value As String)
   On Error GoTo ErrHandle
   mRefNo = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_p_REFNO")
   Err.Raise gErrhandler.LastErrNo, "PropLet_p_REFNO", gErrhandler.LastErrMsg
End Property

Public Property Let P_SRH_REFNO(value As String)
   On Error GoTo ErrHandle
   mSrhRefNo = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_p_SRH_REFNO")
   Err.Raise gErrhandler.LastErrNo, "PropLet_p_SRH_REFNO", gErrhandler.LastErrMsg
End Property

Public Property Let P_REFID(value As String)
   On Error GoTo ErrHandle
   mRefId = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_p_REFID")
   Err.Raise gErrhandler.LastErrNo, "PropLet_p_REFID", gErrhandler.LastErrMsg
End Property

Public Property Let P_REFTYPE(value As Integer)
   On Error GoTo ErrHandle
   mRefType = value
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_p_REFTYPE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_p_REFTYPE", gErrhandler.LastErrMsg
End Property

Private Function CheckFull() As Boolean
   On Error GoTo ErrHandle

   CheckFull = False
   
   If Trim$(txtP128.Text) = "" And Trim$(txtPay.Text) = "" And Trim$(txtRefund.Text) = "" And Trim$(txtRefReq.Text) = "" Then GoTo BEFORE_EXIT
      
   If mskDate.Text = gConstMskDate Or Trim$(mskDate.Text) = "" Then GoTo BEFORE_EXIT
   
   If InStr(mskDate.Text, "_") Then GoTo BEFORE_EXIT
   
   If Not Validate_Date(mskDate.Text) Then GoTo BEFORE_EXIT
   
   CheckFull = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckFull")
   Err.Raise gErrhandler.LastErrNo, "CheckFull", gErrhandler.LastErrMsg
End Function

Private Sub ClearAll()
   On Error GoTo ErrHandle
   Dim obj As control
      
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox And obj.name <> "mskOrgId" Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   
   optType1.value = True
   optP128.value = True
   cboCreateName.Text = ""
   Call ClearGrid
      
   mskDate.Text = gConstMskDate
   mVL_ID = ""
   sREF_REQ_ID = ""
   mA1PvId = ""
   mREASON = ""
   mInputDate = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearAll", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail()
   On Error GoTo ErrHandle

   txtTotalAmt.Text = ""
   txtVat.Text = ""
   txtExcVatAmt.Text = ""
   txtTax.Text = ""
   txtFine.Text = ""
   txtReqAmt.Text = ""
   txtLoadFileDate.Text = ""
   txtSAPR3.Text = ""
   txtTranferDate.Text = ""
   txtBankId.Text = ""
   
   mPAY_PERIOD_NO = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDocNo()
   On Error GoTo ErrHandle

   txtP128.Text = ""
   txtPay.Text = ""
   txtRefund.Text = ""
   If Not m_301_FLAG = "301" Then mRefNo = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDocNo")
   Err.Raise gErrhandler.LastErrNo, "ClearDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle
   
   mCArrayMain.Clear
   mCArraySub.Clear
   mCGridEXMain.Rebind
   mCGridEXSub.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub CreateNameChangeGetCreatePos()
   On Error GoTo ErrHandle
   Dim strTmp As String
   
   txtCreatePos.Text = cboCreateName.Text2
   
BEFORE_EXIT:
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CreateNameChangeGetCreatePos")
   Err.Raise gErrhandler.LastErrNo, "CreateNameChangeGetCreatePos", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
   On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub GetForRequestAfterReqDate()
Dim sServiceOption As String
   On Error GoTo ErrHandle
   
   If mskDate.Text = gConstMskDate Then
      GoTo BEFORE_EXIT
   End If

   If CheckFull Then
      If Not ValidateData Then GoTo BEFORE_EXIT
      
      If iMode = Add Then
         If optP128.value Then
            If Not LoadListForRequest(REQ_REF_F128, txtP128.Text, sFIRST_TIME_FLAG) Then
               mLock.UnlockUI
               If txtP128.Enabled And txtP128.Visible Then
                  txtP128.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         ElseIf optPay.value Then
            If Not LoadListForRequest(REQ_REF_VOUCHER, txtPay.Text) Then
               mLock.UnlockUI
               If txtPay.Enabled And txtPay.Visible Then
                  txtPay.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         ElseIf optRefund.value Then
            If Not LoadListForRequest(REQ_REF_WITHDRAW, txtRefund.Text) Then
               mLock.UnlockUI
               If txtRefund.Enabled And txtRefund.Visible Then
                  txtRefund.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
            
         If Len(Trim$(txtRefReq.Text)) > 0 Then
            If Not LoadGetForRequestByRefReqId() Then GoTo BEFORE_EXIT
            Call SetEnableOptionReqType(False)
            Call SetEnableOption(False)
            Call SetEnableType("Nothing")
         Else
            If Not LoadGetForRequest Then GoTo BEFORE_EXIT
         End If
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetForRequestAfterReqDate")
   Err.Raise gErrhandler.LastErrNo, "GetForRequestAfterReqDate", gErrhandler.LastErrMsg
End Sub

Private Function GetRefReq() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD    As Long
   Dim rcode    As Long
   Dim Rowcount As Long
   Dim sData  As String
   Dim pData()  As String
   Dim i As Long
   Dim pCode    As String
   Dim pMsg     As String
   Dim cls      As clsPipeData
   GetRefReq = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_REQ_NO", Trim$(txtRefReq.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_REQ_NO", Trim$(txtRefReq.Text)) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", "A") Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "N") Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "R") Then: GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_LstRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
      
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
      
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   If Rowcount <> 1 Then GoTo BEFORE_EXIT

   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.C_COUNT) As String
   
   Call cls.SetValue(COL.C_REQ_ID, "REQ_ID")
   Call cls.SetValue(COL.C_REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.C_REQ_DATE, "REQ_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_TOTAL_DOC_AMT, "TOTAL_DOC_AMT")
   Call cls.SetValue(COL.C_TOTAL_REQ_AMT, "TOTAL_REQ_AMT")
   Call cls.SetValue(COL.C_LOADED_DATE, "LOADED_DATE")
   Call cls.SetValue(COL.C_SAP_R3_NO, "SAP_R3_NO")
   Call cls.SetValue(COL.C_TRANSFERRED_DATE, "TRANSFERRED_DATE")
   Call cls.SetValue(COL.C_RECEIVE_BOOK_NO, "RECEIVE_BOOK_NO")
   Call cls.SetValue(COL.C_PV_TYPE, "PV_TYPE")
   Call cls.SetValue(COL.C_REQ_PER_ID, "REQ_PER_ID")
   Call cls.SetValue(COL.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.C_REQ_REF, "REQ_REF")
   
   mREQ_ID = cls.GetValue(COL.C_REQ_ID)
   txtRefReq.Text = cls.GetValue(COL.C_REQ_NO)
   mREQ_REF = cls.GetValue(COL.C_REQ_REF)
   sFIRST_TIME_FLAG = "N"
   NewRequest_Flag = True
   mRefNo = cls.GetValue(COL.C_DOC_NO)
   sREF_REQ_ID = cls.GetValue(COL.C_REQ_ID)
   
   GetRefReq = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetRefReq")
   Err.Raise gErrhandler.LastErrNo, "GetRefReq", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim pCode As String
   Dim pMsg As String
   Dim oldA1PvId As String
   
   Dim strReqType As String
   Dim recCnt As Integer

   InsertData = False
   
   
   oldA1PvId = ""
   recCnt = 0
   If mCArrayMain.ItemCount > 0 Then mCArrayMain.Clear
   
   If optType1.value = True Then
      strReqType = "1"
   ElseIf optType2.value = True Then
      strReqType = "2"
   End If
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "VL_ID", mVL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE", Trim$(DateDMY2YMD(mskDate.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_OTH_NO", Trim$(txtRefOther.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_TIME_FLAG", sFIRST_TIME_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_REQ_ID", sREF_REQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", strReqType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", txtReqNo.Text) Then GoTo BEFORE_EXIT

   If optP128.value = True Then
      mREQ_REF = "1"
   End If
   If optPay.value = True Then
      mREQ_REF = "2"
      If Not SASDAddVar(gSaSc, pSASD, "A1_PV_ID", mA1PvId) Then GoTo BEFORE_EXIT
   End If
   If optRefund.value = True Then
      mREQ_REF = "3"
   End If
     
   If Not SASDAddVar(gSaSc, pSASD, "REQ_REF", mREQ_REF) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_DOC_AMT", UnFormat_Number(Trim$(txtTotalAmt.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_VAT_AMT", UnFormat_Number(Trim$(txtVat.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_TAX_AMT", UnFormat_Number(Trim$(txtTax.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_FINE_AMT", UnFormat_Number(Trim$(txtFine.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_REQ_AMT", UnFormat_Number(Trim$(txtReqAmt.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_REQ_NO", Trim$(txtRefReq.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_NAME", Trim$(cboCreateName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_POS", Trim$(txtCreatePos.Text)) Then GoTo BEFORE_EXIT
   If optP128.value Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_REF_DOC_NO", txtP128.Text) Then GoTo BEFORE_EXIT
   End If
   If optPay.value Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_REF_DOC_NO", txtPay.Text) Then GoTo BEFORE_EXIT
   End If
   If optRefund.value Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_REF_DOC_NO", txtRefund.Text) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "TAX_RATE", mTAX_RATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   For i = 0 To (grdData.Rowcount - 1)
      If Not SASDAddVar_Array(gSaSc, pSASD, "A1_F128_ID", out1_A1_F128_ID(i), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "E6_F128_ID", out1_E6_F128_ID(i), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "E10_F128_ID", out1_E10_F128_ID(i), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "E11_F128_1_ID", out1_E11_F128_1_ID(i), i) Then GoTo BEFORE_EXIT
      
      If oldA1PvId <> out1_A1_PV_ID(i) Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "A1_PV_ID", out1_A1_PV_ID(i), i) Then GoTo BEFORE_EXIT
         recCnt = recCnt + 1
      End If
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "A2_WD_ID", out1_A2_WD_ID(i), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_PERIOD_NO", out1_PAY_PERIOD_NO(i), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "NO", out1_REQ_NO(i), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOC_AMT", UnFormat_Number(out1_TOTAL_AMT(i)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "VAT_AMT", UnFormat_Number(out1_VAT_AMT(i)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TAX_AMT", UnFormat_Number(out1_TAX_AMT(i)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FINE_AMT", UnFormat_Number(out1_FINE_AMT(i)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REQ_AMT", UnFormat_Number(out1_REQ_AMT(i)), i) Then GoTo BEFORE_EXIT
      
      oldA1PvId = out1_A1_PV_ID(i)
   Next i
   
   If recCnt <> 0 Then
       If Not SASDAddVar(gSaSc, pSASD, "REQ_DOC_CNT", recCnt) Then GoTo BEFORE_EXIT
   Else
       If Not SASDAddVar(gSaSc, pSASD, "REQ_DOC_CNT", mREQ_DOC_CNT) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A3_InsRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mREQ_ID = SASDGetValue(gSaSc, rcode, "REQ_ID")
   out_CREATE_USER = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UPDATE_DATETIME = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   
   mInputDate = ""
   
   InsertData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pCode As String
   Dim pMsg As String

   DeleteData = False
     
   If mCArrayMain.ItemCount > 0 Then mCArrayMain.Clear

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mREQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_DelRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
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

Private Function LoadGetForRequest(Optional pDocNo As String = "") As Boolean
   On Error GoTo ErrHandle
   Dim pSASD  As Long
   Dim rcode  As Long
   Dim Rowcount As Long
   Dim sData  As String
   Dim pData()  As String
   Dim i As Long
   Dim pCode As String
   Dim pMsg As String
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim dtlTaxAmt As Double
   Dim dtlReqAmt As Double

   TotalDocAmt = 0
   TotalVatAmt = 0
   TotalTaxAmt = 0
   TotalFineAmt = 0
   TotalReqAmt = 0
   TotalExcVatAmt = 0
   LoadGetForRequest = False
   mCArrayMain.Clear
   mCArraySub.Clear
   txtTotalAmt.Text = ""
   txtVat.Text = ""
   txtTax.Text = ""
   txtFine.Text = ""
   txtReqAmt.Text = ""
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_TYPE", mRefType) Then GoTo BEFORE_EXIT
   If pDocNo <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim$(pDocNo)) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "REF_ID", mRefId) Then GoTo BEFORE_EXIT
   End If
   
   If Not mPAY_PERIOD_NO = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_PERIOD_NO", mPAY_PERIOD_NO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INPUT_DATE", Trim$(DateDMY2YMD(mskDate.Text))) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_GetForRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   ReDim out1_REQ_NAME(Rowcount - 1) As String
   ReDim out1_TOTAL_AMT(Rowcount - 1) As String
   ReDim out1_VAT_AMT(Rowcount - 1) As String
   ReDim out1_TAX_AMT(Rowcount - 1) As String
   ReDim out1_FINE_AMT(Rowcount - 1) As String
   ReDim out1_REQ_AMT(Rowcount - 1) As String
   ReDim out1_REQ_NO(Rowcount - 1) As String
   ReDim out1_A1_F128_ID(Rowcount - 1) As String
   ReDim out1_E6_F128_ID(Rowcount - 1) As String
   ReDim out1_E10_F128_ID(Rowcount - 1) As String
   ReDim out1_E11_F128_1_ID(Rowcount - 1) As String
   ReDim out1_A1_PV_ID(Rowcount - 1) As String
   ReDim out1_A2_WD_ID(Rowcount - 1) As String
   ReDim out1_PAY_PERIOD_NO(Rowcount - 1) As String
   
   mREQ_DOC_CNT = Rowcount
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COl_OUTPUT2.count, rcode)
   mTAX_RATE = SASDGetValue(gSaSc, rcode, "TAX_RATE")
   Call cls.SetValue(COl_OUTPUT2.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COl_OUTPUT2.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_TAX_AMT, "TAX_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_REQ_NO, "REQ_NO")
   Call cls.SetValue(COl_OUTPUT2.C_A1_F128_ID, "A1_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E6_F128_ID, "E6_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E10_F128_ID, "E10_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E11_F128_1_ID, "E11_F128_1_ID")
   Call cls.SetValue(COl_OUTPUT2.C_A1_PV_ID, "A1_PV_ID")
   Call cls.SetValue(COl_OUTPUT2.C_A2_WD_ID, "A2_WD_ID")
   Call cls.SetValue(COl_OUTPUT2.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")

   mCArrayMain.Clear
   ReDim pData(COl_OUTPUT2.count) As String
   For i = 0 To Rowcount - 1
     dtlTaxAmt = 0
     dtlReqAmt = 0
     
     dtlTaxAmt = val(cls.GetValue(COl_OUTPUT2.C_TAX_AMT))
     dtlReqAmt = val(cls.GetValue(COl_OUTPUT2.C_REQ_AMT))
     
      out1_REQ_NAME(i) = cls.GetValue(COl_OUTPUT2.C_REQ_NAME)
      out1_TOTAL_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_TOTAL_AMT))
      out1_VAT_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_VAT_AMT))
      out1_TAX_AMT(i) = Format_Number(str(Round(dtlTaxAmt, 2)))
      out1_FINE_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_FINE_AMT))
      out1_REQ_AMT(i) = Format_Number(str(Round(dtlReqAmt, 2)))
      out1_REQ_NO(i) = cls.GetValue(COl_OUTPUT2.C_REQ_NO)
      out1_A1_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_A1_F128_ID)
      out1_E6_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_E6_F128_ID)
      out1_E10_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_E10_F128_ID)
      out1_E11_F128_1_ID(i) = cls.GetValue(COl_OUTPUT2.C_E11_F128_1_ID)
      out1_A1_PV_ID(i) = cls.GetValue(COl_OUTPUT2.C_A1_PV_ID)
      out1_A2_WD_ID(i) = cls.GetValue(COl_OUTPUT2.C_A2_WD_ID)
      out1_PAY_PERIOD_NO(i) = cls.GetValue(COl_OUTPUT2.C_PAY_PERIOD_NO)
      
      If (out1_A1_F128_ID(i) <> "" Or out1_E6_F128_ID(i) <> "" Or out1_E10_F128_ID(i) <> "" Or out1_E11_F128_1_ID(i) <> "") And out1_A1_PV_ID(i) <> "" Then
         out1_A1_PV_ID(i) = ""
      End If

      If (out1_A1_F128_ID(i) <> "" Or out1_E6_F128_ID(i) <> "" Or out1_E10_F128_ID(i) <> "" Or out1_E11_F128_1_ID(i) <> "") Then
         mA1PvId = mRefId
      End If

      pData(COl_OUTPUT2.C_NO) = i + 1
      pData(COl_OUTPUT2.C_REQ_NAME) = out1_REQ_NAME(i)
      pData(COl_OUTPUT2.C_TOTAL_AMT) = out1_TOTAL_AMT(i)
      pData(COl_OUTPUT2.C_VAT_AMT) = out1_VAT_AMT(i)
      pData(COl_OUTPUT2.C_TAX_AMT) = out1_TAX_AMT(i)
      pData(COl_OUTPUT2.C_FINE_AMT) = out1_FINE_AMT(i)
      pData(COl_OUTPUT2.C_REQ_AMT) = out1_REQ_AMT(i)
      
      TotalDocAmt = TotalDocAmt + val(UnFormat_Number(out1_TOTAL_AMT(i)))
      TotalVatAmt = TotalVatAmt + val(UnFormat_Number(out1_VAT_AMT(i)))
      TotalTaxAmt = TotalTaxAmt + dtlTaxAmt
      TotalFineAmt = TotalFineAmt + val(UnFormat_Number(out1_FINE_AMT(i)))
      TotalReqAmt = TotalReqAmt + dtlReqAmt
      TotalExcVatAmt = TotalExcVatAmt + val(UnFormat_Number(out1_TOTAL_AMT(i))) - val(UnFormat_Number(out1_VAT_AMT(i)))
      
      pData(COl_OUTPUT2.C_EXCLUDE_VAT_AMT) = Format_Number(val(UnFormat_Number(out1_TOTAL_AMT(i))) - val(UnFormat_Number(out1_VAT_AMT(i))))
      
      mCArrayMain.Add pData
   Next i
   
   If TotalTaxAmt > 0 Then
      editTaxFlag = True
   Else
      editTaxFlag = False
   End If
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "GFMIS_ACC_CNT"))
   If Rowcount > 0 Then
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, columnpipe, Rowcount, COL_DETAIL_GRID.count, rcode)
      Call cls2.SetValue(COL_DETAIL_GRID.GFMIS_ACC_ID, "GFMIS_ACC_ID")
      Call cls2.SetValue(COL_DETAIL_GRID.GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
      Call cls2.SetValue(COL_DETAIL_GRID.DEBIT_AMT, "DEBIT_AMT")
         
      mCArraySub.Clear
      ReDim pData(COL_DETAIL_GRID.count) As String
      For i = 0 To Rowcount - 1
         pData(COL_DETAIL_GRID.GFMIS_ACC_CODE) = cls2.GetValue(COL_DETAIL_GRID.GFMIS_ACC_CODE)
         pData(COL_DETAIL_GRID.DEBIT_AMT) = Format_Number(cls2.GetValue(COL_DETAIL_GRID.DEBIT_AMT))
         mCArraySub.Add pData
      Next i
   End If
   
   If TotalDocAmt <> 0 Or TotalVatAmt <> 0 Or TotalTaxAmt <> 0 Or TotalFineAmt <> 0 Or TotalReqAmt <> 0 Then
      txtTotalAmt.Text = Format_Number(str$(TotalDocAmt))
      txtVat.Text = Format_Number(str$(TotalVatAmt))
      txtTax.Text = Format_Number(str$(Round(TotalTaxAmt, 2)))
      txtFine.Text = Format_Number(str$(TotalFineAmt))
      TotalReqAmt = val(UnFormat_Number(txtTotalAmt.Text)) - val(UnFormat_Number(txtTax.Text))
      txtReqAmt.Text = Format_Number(str$(Round(TotalReqAmt, 2)))
      txtExcVatAmt.Text = Format_Number(str$(TotalExcVatAmt))
   End If
   
   If val(Unformat_Money(txtTax.Text)) <> 0 Then txtTax.Enabled = True
   
   LoadGetForRequest = True
BEFORE_EXIT:
   mCGridEXMain.Rebind
   mCGridEXSub.Rebind
   If Not cls Is Nothing Then Set cls = Nothing
   If Not cls2 Is Nothing Then Set cls2 = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetForRequest")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadGetForRequestByRefReqId() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD    As Long
   Dim rcode    As Long
   Dim Rowcount As Long
   Dim sData    As String
   Dim pData()  As String
   Dim i        As Long
   Dim pCode    As String
   Dim pMsg     As String
   Dim cls      As clsPipeData
   Dim cls2     As clsPipeData
   Dim docNo    As String
   Dim dtlTaxAmt As Double
   Dim dtlReqAmt As Double
   Dim sReqType As String

   LoadGetForRequestByRefReqId = False
   TotalDocAmt = 0
   TotalVatAmt = 0
   TotalTaxAmt = 0
   TotalFineAmt = 0
   TotalReqAmt = 0
   mCArrayMain.Clear
   mCArraySub.Clear
   txtTotalAmt.Text = ""
   txtVat.Text = ""
   txtTax.Text = ""
   txtFine.Text = ""
   txtReqAmt.Text = ""
   mInputDate = ""
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_REQ_NO", txtRefReq.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INPUT_DATE", Trim$(DateDMY2YMD(mskDate.Text))) Then GoTo BEFORE_EXIT
     If Not SASDAddVar(gSaSc, pSASD, "STATUS", "N") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_GetForRequestByRefReqId", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mREQ_REF = SASDGetValue(gSaSc, rcode, "REQ_REF")
   docNo = SASDGetValue(gSaSc, rcode, "DOC_NO")
   sREF_REQ_ID = SASDGetValue(gSaSc, rcode, "REF_REQ_ID")
   mVL_ID = SASDGetValue(gSaSc, rcode, "VL_ID")
   mA1PvId = SASDGetValue(gSaSc, rcode, "REF_A1_PV_ID")
   sDebitReqType = SASDGetValue(gSaSc, rcode, "REQ_TYPE")
   
   If mREQ_REF = REQ_REF_F128 Then
      optP128.value = True
      txtP128.Text = docNo
   ElseIf mREQ_REF = REQ_REF_VOUCHER Then
      optPay.value = True
      txtPay.Text = docNo
   ElseIf mREQ_REF = REQ_REF_WITHDRAW Then
      optRefund.value = True
      txtRefund.Text = docNo
   End If
   mRefNo = docNo
   
   sFIRST_TIME_FLAG = "N"
   NewRequest_Flag = True
   
   If sDebitReqType <> "" Then
        If sDebitReqType = "1" Then
              optType1.value = True
              optType2.value = False
        ElseIf sDebitReqType = "2" Then
              optType1.value = False
              optType2.value = True
        End If

        Call SetEnableOptionReqType(False)
   End If
      
   '   mREQ_ID = cls.GetValue(COL.C_REQ_ID)
   '   txtRefReq.Text = cls.GetValue(COL.C_REQ_NO)
   '   mREQ_REF = cls.GetValue(COL.C_REQ_REF)
   '   mREF_NO = cls.GetValue(COL.C_DOC_NO)
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   ReDim out1_REQ_NAME(Rowcount - 1) As String
   ReDim out1_TOTAL_AMT(Rowcount - 1) As String
   ReDim out1_VAT_AMT(Rowcount - 1) As String
   ReDim out1_TAX_AMT(Rowcount - 1) As String
   ReDim out1_FINE_AMT(Rowcount - 1) As String
   ReDim out1_REQ_AMT(Rowcount - 1) As String
   ReDim out1_REQ_NO(Rowcount - 1) As String
   ReDim out1_A1_F128_ID(Rowcount - 1) As String
   ReDim out1_E6_F128_ID(Rowcount - 1) As String
   ReDim out1_E10_F128_ID(Rowcount - 1) As String
   ReDim out1_E11_F128_1_ID(Rowcount - 1) As String
   ReDim out1_A1_PV_ID(Rowcount - 1) As String
   ReDim out1_A2_WD_ID(Rowcount - 1) As String
   ReDim out1_PAY_PERIOD_NO(Rowcount - 1) As String
   
   mREQ_DOC_CNT = Rowcount
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COl_OUTPUT2.count, rcode)
   mTAX_RATE = SASDGetValue(gSaSc, rcode, "TAX_RATE")
   Call cls.SetValue(COl_OUTPUT2.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COl_OUTPUT2.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_TAX_AMT, "TAX_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_REQ_NO, "REQ_NO")
   Call cls.SetValue(COl_OUTPUT2.C_A1_F128_ID, "A1_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E6_F128_ID, "E6_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E10_F128_ID, "E10_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E11_F128_1_ID, "E11_F128_1_ID")
   Call cls.SetValue(COl_OUTPUT2.C_A1_PV_ID, "A1_PV_ID")
   Call cls.SetValue(COl_OUTPUT2.C_A2_WD_ID, "A2_WD_ID")
   Call cls.SetValue(COl_OUTPUT2.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")

   mCArrayMain.Clear
   ReDim pData(COl_OUTPUT2.count) As String
   For i = 0 To Rowcount - 1
      dtlTaxAmt = 0
      dtlReqAmt = 0
      
      out1_REQ_NAME(i) = cls.GetValue(COl_OUTPUT2.C_REQ_NAME)
      out1_TOTAL_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_TOTAL_AMT))
      out1_VAT_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_VAT_AMT))
      dtlTaxAmt = val(cls.GetValue(COl_OUTPUT2.C_TAX_AMT))
      dtlReqAmt = val(cls.GetValue(COl_OUTPUT2.C_REQ_AMT))
      
      out1_TAX_AMT(i) = Format_Number(str(Round(dtlTaxAmt, 2)))
      out1_FINE_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_FINE_AMT))
      out1_REQ_AMT(i) = Format_Number(str(Round(dtlReqAmt, 2)))
      out1_REQ_NO(i) = cls.GetValue(COl_OUTPUT2.C_REQ_NO)
      out1_A1_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_A1_F128_ID)
      out1_E6_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_E6_F128_ID)
      out1_E10_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_E10_F128_ID)
      out1_E11_F128_1_ID(i) = cls.GetValue(COl_OUTPUT2.C_E11_F128_1_ID)
      out1_A1_PV_ID(i) = cls.GetValue(COl_OUTPUT2.C_A1_PV_ID)
      out1_A2_WD_ID(i) = cls.GetValue(COl_OUTPUT2.C_A2_WD_ID)
      
      out1_PAY_PERIOD_NO(i) = cls.GetValue(COl_OUTPUT2.C_PAY_PERIOD_NO)
      
      pData(COl_OUTPUT2.C_NO) = i + 1
      pData(COl_OUTPUT2.C_REQ_NAME) = out1_REQ_NAME(i)
      pData(COl_OUTPUT2.C_TOTAL_AMT) = out1_TOTAL_AMT(i)
      pData(COl_OUTPUT2.C_VAT_AMT) = out1_VAT_AMT(i)
      pData(COl_OUTPUT2.C_TAX_AMT) = out1_TAX_AMT(i)
      pData(COl_OUTPUT2.C_FINE_AMT) = out1_FINE_AMT(i)
      pData(COl_OUTPUT2.C_REQ_AMT) = out1_REQ_AMT(i)
      TotalDocAmt = TotalDocAmt + val(UnFormat_Number(out1_TOTAL_AMT(i)))
      TotalVatAmt = TotalVatAmt + val(UnFormat_Number(out1_VAT_AMT(i)))
      TotalTaxAmt = TotalTaxAmt + dtlTaxAmt
      TotalFineAmt = TotalFineAmt + val(UnFormat_Number(out1_FINE_AMT(i)))
      TotalReqAmt = TotalReqAmt + dtlReqAmt
      TotalExcVatAmt = TotalDocAmt - TotalVatAmt
      pData(COl_OUTPUT2.C_EXCLUDE_VAT_AMT) = Format_Number(val(UnFormat_Number(out1_TOTAL_AMT(i))) - val(UnFormat_Number(out1_VAT_AMT(i))))
      mCArrayMain.Add pData
   Next i

   Rowcount = val(SASDGetValue(gSaSc, rcode, "GFMIS_ACC_CNT"))
   If Rowcount > 0 Then
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, columnpipe, Rowcount, COL_DETAIL_GRID.count, rcode)
      Call cls2.SetValue(COL_DETAIL_GRID.GFMIS_ACC_ID, "GFMIS_ACC_ID")
      Call cls2.SetValue(COL_DETAIL_GRID.GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
      Call cls2.SetValue(COL_DETAIL_GRID.DEBIT_AMT, "DEBIT_AMT")
         
      mCArraySub.Clear
      ReDim pData(COL_DETAIL_GRID.count) As String
      For i = 0 To Rowcount - 1
         pData(COL_DETAIL_GRID.GFMIS_ACC_CODE) = cls2.GetValue(COL_DETAIL_GRID.GFMIS_ACC_CODE)
         pData(COL_DETAIL_GRID.DEBIT_AMT) = Format_Number(cls2.GetValue(COL_DETAIL_GRID.DEBIT_AMT))
         mCArraySub.Add pData
      Next i
   End If
   
   If TotalDocAmt <> 0 Or TotalVatAmt <> 0 Or TotalTaxAmt <> 0 Or TotalFineAmt <> 0 Or TotalReqAmt <> 0 Then
      txtTotalAmt.Text = Format_Number(str$(TotalDocAmt))
      txtVat.Text = Format_Number(str$(TotalVatAmt))
      txtTax.Text = Format_Number(str$(Round(TotalTaxAmt, 2)))
      txtFine.Text = Format_Number(str$(TotalFineAmt))
      txtReqAmt.Text = Format_Number(str$(Round(TotalReqAmt, 2)))
      txtExcVatAmt.Text = Format_Number(str$(TotalExcVatAmt))
   End If
   
   If val(Unformat_Money(txtTax.Text)) <> 0 Then txtTax.Enabled = True
   
   LoadGetForRequestByRefReqId = True
   
BEFORE_EXIT:
   mCGridEXMain.Rebind
   mCGridEXSub.Rebind
   If Not cls Is Nothing Then Set cls = Nothing
   If Not cls2 Is Nothing Then Set cls2 = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetForRequestByRefReqId")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadGetRequest() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD    As Long
   Dim rcode    As Long
   Dim Rowcount As Long
   Dim sData    As String
   Dim pData()  As String
   Dim i        As Long
   Dim pCode    As String
   Dim pMsg     As String
   Dim cls      As clsPipeData
   Dim cls2     As clsPipeData
   LoadGetRequest = False
   mCArrayMain.Clear
   mCArraySub.Clear

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mREQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", mRefReqNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_GetRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   ReDim out1_REQ_NAME(0 To Rowcount - 1) As String
   ReDim out1_TOTAL_AMT(0 To Rowcount - 1) As String
   ReDim out1_VAT_AMT(0 To Rowcount - 1) As String
   ReDim out1_TAX_AMT(0 To Rowcount - 1) As String
   ReDim out1_FINE_AMT(0 To Rowcount - 1) As String
   ReDim out1_REQ_AMT(0 To Rowcount - 1) As String
   ReDim out1_REQ_NO(0 To Rowcount - 1) As String
   ReDim out1_A1_F128_ID(0 To Rowcount - 1) As String
   ReDim out1_E6_F128_ID(0 To Rowcount - 1) As String
   ReDim out1_E10_F128_ID(0 To Rowcount - 1) As String
   ReDim out1_E11_F128_1_ID(0 To Rowcount - 1) As String
   ReDim out1_A1_PV_ID(0 To Rowcount - 1) As String
   ReDim out1_A2_WD_ID(0 To Rowcount - 1) As String
   ReDim out1_PAY_PERIOD_NO(0 To Rowcount - 1) As String
   
   mREQ_DOC_CNT = Rowcount
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COl_OUTPUT2.count, rcode)
   
   Call cls.SetValue(COl_OUTPUT2.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COl_OUTPUT2.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
   Call cls.SetValue(COl_OUTPUT2.C_A1_F128_ID, "A1_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E6_F128_ID, "E6_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E10_F128_ID, "E10_F128_ID")
   Call cls.SetValue(COl_OUTPUT2.C_E11_F128_1_ID, "E11_F128_1_ID")
   Call cls.SetValue(COl_OUTPUT2.C_A1_PV_ID, "A1_PV_ID")
   Call cls.SetValue(COl_OUTPUT2.C_A2_WD_ID, "A2_WD_ID")
   Call cls.SetValue(COl_OUTPUT2.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_TAX_AMT, "TAX_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COl_OUTPUT2.C_SELLER_RECEIPT_NO, "SELLER_RECEIPT_NO")
   Call cls.SetValue(COl_OUTPUT2.C_TAX_DOC_NO, "TAX_DOC_NO")

   sStatus = SASDGetValue(gSaSc, rcode, "STATUS")
   mVL_ID = SASDGetValue(gSaSc, rcode, "VL_ID")
   txtRefOther.Text = SASDGetValue(gSaSc, rcode, "REQ_OTH_NO")
   mA1PvId = SASDGetValue(gSaSc, rcode, "A1_PV_ID")
   
   sREF_REQ_NO = SASDGetValue(gSaSc, rcode, "REF_REQ_NO")
   
   
   If Not NewRequest_Flag Then
      txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
      txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
      txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
      txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
      mskDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "REQ_DATE"))
      txtReqNo.Text = SASDGetValue(gSaSc, rcode, "REQ_NO")
      txtRefReq.Text = sREF_REQ_NO
      sFIRST_TIME_FLAG = SASDGetValue(gSaSc, rcode, "FIRST_TIME_FLAG")
      sDOC_RECEIVE_DATE = SASDGetValue(gSaSc, rcode, "DOC_RECEIVE_DATE")
      sREF_REQ_TOTAL_TAX_AMT = SASDGetValue(gSaSc, rcode, "REF_TOTAL_TAX_AMT")
      sREF_REQ_ID = SASDGetValue(gSaSc, rcode, "REF_REQ_ID")
      If sFIRST_TIME_FLAG = "N" Then
         optNewRefReq.value = True
         txtRefReq.Text = sREF_REQ_NO
      Else
         optFirstTime.value = True
      End If
   Else
      sREF_REQ_ID = SASDGetValue(gSaSc, rcode, "REQ_ID")
   End If
   
   sReq_Type = SASDGetValue(gSaSc, rcode, "REQ_TYPE")
   
   If sReq_Type = "1" Then
      optType1.value = True
   ElseIf sReq_Type = "2" Then
      optType2.value = True
   End If
   
   sREQ_REF = SASDGetValue(gSaSc, rcode, "REQ_REF")
   
   If sREQ_REF = "1" Then
      optP128.value = True
   ElseIf sREQ_REF = "2" Then
      optPay.value = True
   ElseIf sREQ_REF = "3" Then
      optRefund.value = True
   End If
   
   txtP128.Text = SASDGetValue(gSaSc, rcode, "F128_NO")
   sRealF128No = SASDGetValue(gSaSc, rcode, "REAL_F128_NO")
   txtPay.Text = SASDGetValue(gSaSc, rcode, "PV_NO")
   txtRefund.Text = SASDGetValue(gSaSc, rcode, "WD_DOC_NO")
   cboCreateName.Text = SASDGetValue(gSaSc, rcode, "CREATE_NAME")
   txtCreatePos.Text = SASDGetValue(gSaSc, rcode, "CREATE_POS")
   
   If sStatus = "Y" Then
      chkCancel.value = 0
      txtReason.Enabled = False
   End If

   If sStatus = "N" Then
      If Not NewRequest_Flag Then
         chkCancel.value = 2
      End If
   End If
   txtReason.Text = SASDGetValue(gSaSc, rcode, "REASON")
   mREASON = txtReason.Text
   
   'txtReason.Text = SASDGetValue(gSaSc, rcode, "REASON")
   txtLoadFileDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "LOADED_DATE"))
   txtSAPR3.Text = SASDGetValue(gSaSc, rcode, "SAP_R3_NO")
   txtTranferDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "TRANSFERRED_DATE"))
   txtBankId.Text = Format_BookBankNo(SASDGetValue(gSaSc, rcode, "RECEIVE_BOOK_NO"))
   sCQ_AVAILABLE_AMT = SASDGetValue(gSaSc, rcode, "CQ_AVAILABLE_AMT")
   
   txtVat.Text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_VAT_AMT"))
   txtFine.Text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_FINE_AMT"))
   txtReqAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_REQ_AMT"))
   
   txtTax.Text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_TAX_AMT"))
   txtTotalAmt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_DOC_AMT"))
   txtExcVatAmt.Text = Format_Number(UnFormat_Number(txtTotalAmt.Text) - UnFormat_Number(txtVat.Text))
      
   mCArrayMain.Clear
   ReDim pData(COl_OUTPUT2.count) As String
   For i = 0 To Rowcount - 1
      out1_REQ_NAME(i) = cls.GetValue(COl_OUTPUT2.C_REQ_NAME)
      out1_TOTAL_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_TOTAL_AMT))
      out1_VAT_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_VAT_AMT))
      out1_TAX_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_TAX_AMT))

      out1_FINE_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_FINE_AMT))
      out1_REQ_AMT(i) = Format_Number(cls.GetValue(COl_OUTPUT2.C_REQ_AMT))
      
      out1_PAY_PERIOD_NO(i) = cls.GetValue(COl_OUTPUT2.C_PAY_PERIOD_NO)
      
      out1_A1_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_A1_F128_ID)
      out1_E6_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_E6_F128_ID)
      out1_E10_F128_ID(i) = cls.GetValue(COl_OUTPUT2.C_E10_F128_ID)
      out1_E11_F128_1_ID(i) = cls.GetValue(COl_OUTPUT2.C_E11_F128_1_ID)
      out1_A1_PV_ID(i) = cls.GetValue(COl_OUTPUT2.C_A1_PV_ID)
      out1_A2_WD_ID(i) = cls.GetValue(COl_OUTPUT2.C_A2_WD_ID)
      
      pData(COl_OUTPUT2.C_NO) = i + 1
      pData(COl_OUTPUT2.C_REQ_NAME) = out1_REQ_NAME(i)
      pData(COl_OUTPUT2.C_TOTAL_AMT) = out1_TOTAL_AMT(i)
      pData(COl_OUTPUT2.C_VAT_AMT) = out1_VAT_AMT(i)
      pData(COl_OUTPUT2.C_EXCLUDE_VAT_AMT) = Format_Number(UnFormat_Number(out1_TOTAL_AMT(i)) - UnFormat_Number(out1_VAT_AMT(i)))
      pData(COl_OUTPUT2.C_TAX_AMT) = out1_TAX_AMT(i)
      pData(COl_OUTPUT2.C_FINE_AMT) = out1_FINE_AMT(i)
      pData(COl_OUTPUT2.C_REQ_AMT) = out1_REQ_AMT(i)
      pData(COl_OUTPUT2.C_SELLER_RECEIPT_NO) = cls.GetValue(COl_OUTPUT2.C_SELLER_RECEIPT_NO)
      pData(COl_OUTPUT2.C_TAX_DOC_NO) = cls.GetValue(COl_OUTPUT2.C_TAX_DOC_NO)
      mCArrayMain.Add pData
   Next i
   mCGridEXMain.Rebind

   Rowcount = val(SASDGetValue(gSaSc, rcode, "GFMIS_ACC_COUNT"))
   If Rowcount > 0 Then
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, columnpipe, Rowcount, COL_DETAIL_GRID.count, rcode)
      Call cls2.SetValue(COL_DETAIL_GRID.GFMIS_ACC_ID, "GFMIS_ACC_ID")
      Call cls2.SetValue(COL_DETAIL_GRID.GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
      Call cls2.SetValue(COL_DETAIL_GRID.DEBIT_AMT, "DEBIT_AMT")
         
      mCArraySub.Clear
      ReDim pData(COL_DETAIL_GRID.count) As String
      For i = 0 To Rowcount - 1
         pData(COL_DETAIL_GRID.GFMIS_ACC_CODE) = cls2.GetValue(COL_DETAIL_GRID.GFMIS_ACC_CODE)
         pData(COL_DETAIL_GRID.DEBIT_AMT) = Format_Number(cls2.GetValue(COL_DETAIL_GRID.DEBIT_AMT))
         mCArraySub.Add pData
      Next i
      mCGridEXSub.Rebind
   End If
   'เพิ่ม 26/2/2562
  Call SetEnableOptionReqType(False)
   LoadGetRequest = True
   
BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   If Not cls2 Is Nothing Then Set cls2 = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetRequest")
   Err.Raise gErrhandler.LastErrNo, "LoadGetRequest", gErrhandler.LastErrMsg
End Function

Private Function LoadListForRequest(pReqRef As String, pDocNo As String, Optional opt As String = CONST_FIRST_REQUEST) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD         As Long
   Dim rcode         As Long
   Dim Rowcount      As Long
   Dim sData         As String
   Dim pData()       As String
   Dim i             As Long
   Dim pCode         As String
   Dim pMsg          As String
   Dim cls           As clsPipeData

   Dim frmSelectF128 As frmACCS302_4
   Dim tmpGridArray  As CgrdArray

   LoadListForRequest = False

   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   Select Case opt
      Case CONST_FIRST_REQUEST
         If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT
      
         If Not SASDAddVar(gSaSc, pSASD, "REQ_REF", pReqRef) Then: GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then: GoTo BEFORE_EXIT
         If m_301_FLAG = "301" Then
            If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(mSrhRefNo)) Then: GoTo BEFORE_EXIT
         Else
            If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(pDocNo)) Then: GoTo BEFORE_EXIT
         End If
         If optNewRefReq.value = True Then
            If Not SASDAddVar(gSaSc, pSASD, "VL_DOC_STATUS", "Y") Then: GoTo BEFORE_EXIT
         Else
            If Not SASDAddVar(gSaSc, pSASD, "VL_DOC_STATUS", "N") Then: GoTo BEFORE_EXIT
         End If
         
      Case CONST_NEW_REQUEST
         If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "R") Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", sREF_REQ_ID) Then GoTo BEFORE_EXIT
   
   End Select

   If Not CallService(gSaSc, "A3_LstForRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   If Not cls.Init(gSaSc, columnpipe, Rowcount, TMP_COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   ReDim pData(TMP_COL.C_COUNT) As String

   Call cls.SetValue(TMP_COL.C_VL_ID, "VL_ID")
   Call cls.SetValue(TMP_COL.C_REF_TYPE, "REF_TYPE")
   Call cls.SetValue(TMP_COL.C_REF_ID, "REF_ID")
   Call cls.SetValue(TMP_COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(TMP_COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(TMP_COL.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(TMP_COL.C_REQ_AMT, "REQ_AMT")
   Call cls.SetValue(TMP_COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
   Call cls.SetValue(TMP_COL.C_DEBIT_REQ_TYPE, "DEBIT_REQ_TYPE")
      
   If Rowcount > 1 Then
      Set frmSelectF128 = New frmACCS302_4
      Set tmpGridArray = New CgrdArray
      Call tmpGridArray.Init(TMP_COL.C_COUNT)
      
      For i = 0 To Rowcount - 1
         pData(TMP_COL.C_VL_ID) = cls.GetValue(TMP_COL.C_VL_ID)
         pData(TMP_COL.C_DOC_DATE) = cls.GetValue(TMP_COL.C_DOC_DATE)
         pData(TMP_COL.C_REF_TYPE) = val(cls.GetValue(TMP_COL.C_REF_TYPE))
         pData(TMP_COL.C_REF_ID) = cls.GetValue(TMP_COL.C_REF_ID)
         pData(TMP_COL.C_DOC_NO) = cls.GetValue(TMP_COL.C_DOC_NO)
         pData(TMP_COL.C_REQ_NAME) = cls.GetValue(TMP_COL.C_REQ_NAME)
         pData(TMP_COL.C_REQ_AMT) = Format_Number(cls.GetValue(TMP_COL.C_REQ_AMT))
         pData(TMP_COL.C_PAY_PERIOD_NO) = cls.GetValue(TMP_COL.C_PAY_PERIOD_NO)
         
         If pData(TMP_COL.C_PAY_PERIOD_NO) <> "" Then
            pData(TMP_COL.C_DOC_NO) = FormatDocNoWithPayPeriodNo(pData(TMP_COL.C_DOC_NO), pData(TMP_COL.C_PAY_PERIOD_NO)) 'pData(TMP_COL.C_DOC_NO) & " (งวดที่ " & pData(TMP_COL.C_PAY_PERIOD_NO) & ")"
         End If
         
         pData(TMP_COL.C_DEBIT_REQ_TYPE) = cls.GetValue(TMP_COL.C_DEBIT_REQ_TYPE)
         
         Call tmpGridArray.Add(pData)
      Next i
      
      Set frmSelectF128.mGridArrayInput = tmpGridArray
      
      frmSelectF128.Show vbModal, Me
      
      If frmSelectF128.gSelectCancel Then GoTo BEFORE_EXIT
      
      mVL_ID = frmSelectF128.gVlId
      mInputDate = frmSelectF128.gDocDate

      
      mRefType = frmSelectF128.gRefType
      mRefId = frmSelectF128.gRefId
      mPAY_PERIOD_NO = frmSelectF128.gPayPeriodNo
      sDebitReqType = frmSelectF128.gDebitReqType
      
   Else
      mVL_ID = cls.GetValue(TMP_COL.C_VL_ID)
      mInputDate = cls.GetValue(TMP_COL.C_DOC_DATE)

        
      mRefType = cls.GetValue(TMP_COL.C_REF_TYPE)
      mRefId = cls.GetValue(TMP_COL.C_REF_ID)
      mPAY_PERIOD_NO = cls.GetValue(TMP_COL.C_PAY_PERIOD_NO)
      sDebitReqType = cls.GetValue(TMP_COL.C_DEBIT_REQ_TYPE)
   End If
   
    If sDebitReqType <> "" Then
          If sDebitReqType = "1" Then
                optType1.value = True
                optType2.value = False
          ElseIf sDebitReqType = "2" Then
                optType1.value = False
                optType2.value = True
          End If

           Call SetEnableOptionReqType(False)
    Else
    '14/02/2562
          'If gUser.ORG_CENTER = "Y" Then
             Call SetEnableOptionReqType(True)
     '     Else
      '       optType2.value = True
        '     Call SetEnableOptionReqType(False)
       '   End If
    End If
   LoadListForRequest = True
   
BEFORE_EXIT:
   mCGridEXMain.Rebind
   mCGridEXSub.Rebind
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadListForRequest")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetEnableDetail(pData As Boolean)
   On Error GoTo ErrHandle

   chkCancel.Enabled = pData
   txtRefOther.Enabled = pData
   mskDate.Enabled = pData
   cmdCalen.Enabled = pData
   cboCreateName.Enabled = pData
   txtCreatePos.Enabled = pData
'   If gUser.ORG_CENTER = "Y" Then
'      txtReqNo.Enabled = False
'      lblReqNo.ForeColor = CONST_TEXT_BLACK ', CONST_TEXT_BLUE
'   Else
      txtReqNo.Enabled = pData 'And (iMode <> edit)
      
      lblReqNo.ForeColor = IIf(txtReqNo.Enabled, CONST_TEXT_BLUE, CONST_TEXT_BLACK)
'   End If

  If iMode = Add Or iMode = edit Then
      txtTax.InputStyle = eCurrency
      txtTax.alignment = vbRightJustify
      txtTax.MaxValue = 9999999999999.99
       If val(Unformat_Money(txtTax.Text)) <> 0 Then
            txtTax.Enabled = True
       Else
            txtTax.Enabled = False
       End If
  Else
     txtTax.Enabled = False
  End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableDetail")
   Err.Raise gErrhandler.LastErrNo, "SetEnableDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableFieldNewReq(pData As Boolean)
   On Error GoTo ErrHandle

   txtRefReq.Enabled = pData
   cmdSearchReq.Enabled = pData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableFieldNewReq")
   Err.Raise gErrhandler.LastErrNo, "SetEnableFieldNewReq", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableNewRequest(pData As Boolean)
   On Error GoTo ErrHandle
   
   optFirstTime.Enabled = pData
   optNewRefReq.Enabled = pData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableNewRequest")
   Err.Raise gErrhandler.LastErrNo, "SetEnableNewRequest", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableOption(pData As Boolean)
   On Error GoTo ErrHandle

   optP128.Enabled = pData
   optPay.Enabled = pData
   'optRefund.Enabled = False
   'If gUser.ORG_CENTER = "Y" Then
   optRefund.Enabled = pData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableOption")
   Err.Raise gErrhandler.LastErrNo, "SetEnableOption", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableOptionReqType(pData As Boolean)
   On Error GoTo ErrHandle

   optType1.Enabled = pData 'And (gUser.ORG_CENTER = "Y") 14/02/2562
   optType2.Enabled = pData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableOptionReqType")
   Err.Raise gErrhandler.LastErrNo, "SetEnableOptionReqType", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableType(pData As String)
   On Error GoTo ErrHandle

   Select Case pData
      Case "P128"
         optType1.value = True
         '14/02/2562
         'If gUser.ORG_CENTER = "Y" Then
          '  optType1.value = True
        ' Else
        '    optType2.value = True
      '   End If

         optP128.Enabled = True
         optP128.value = True
         cmdP128.Enabled = True
         txtP128.Enabled = True And (Not optNewRefReq.value)
         
         optPay.Enabled = True
         optPay.value = False
         cmdPay.Enabled = False
         txtPay.Enabled = False
         
         optRefund.Enabled = True
         optRefund.value = False
         cmdRefund.Enabled = False
         txtRefund.Enabled = False

      Case "Pay"
         optType2.value = True
            
         optP128.Enabled = True
         optP128.value = False
         cmdP128.Enabled = False
         txtP128.Enabled = False
         
         optPay.Enabled = True
         optPay.value = True
         cmdPay.Enabled = True
         txtPay.Enabled = True

         optRefund.Enabled = True
         optRefund.value = False
         cmdRefund.Enabled = False
         txtRefund.Enabled = False

      Case "Refund"
         optType2.value = True
            
         optP128.Enabled = True
         optP128.value = False
         cmdP128.Enabled = False
         txtP128.Enabled = False
         
         optPay.Enabled = True
         optPay.value = False
         cmdPay.Enabled = False
         txtPay.Enabled = False

         optRefund.Enabled = True
         optRefund.value = True
         cmdRefund.Enabled = True
         txtRefund.Enabled = True

      Case "Type1_P128"
         optType1.value = True
         '14/02/2562
         'If gUser.ORG_CENTER = "Y" Then
         '   optType1.value = True
         'Else
       '     optType2.value = True
        ' End If

         optP128.Enabled = True
         optP128.value = True
         cmdP128.Enabled = True
         txtP128.Enabled = True And (Not optNewRefReq.value)

         optPay.Enabled = True
         optPay.value = False
         cmdPay.Enabled = False
         txtPay.Enabled = False

         optRefund.Enabled = True
         optRefund.value = False
         cmdRefund.Enabled = False
         txtRefund.Enabled = False
            
      Case "Type1_Pay"
         optType1.value = True

         optP128.Enabled = True
         optP128.value = False
         cmdP128.Enabled = False
         txtP128.Enabled = False

         optPay.Enabled = True
         optPay.value = True
         cmdPay.Enabled = True
         txtPay.Enabled = True

         optRefund.Enabled = True
         optRefund.value = False
         cmdRefund.Enabled = False
         txtRefund.Enabled = False

      Case "Type1_Refund"
         optType1.value = True

         optP128.Enabled = True
         optP128.value = False
         cmdP128.Enabled = False
         txtP128.Enabled = False

         optPay.Enabled = True
         optPay.value = False
         cmdPay.Enabled = False
         txtPay.Enabled = False

         optRefund.Enabled = True
         optRefund.value = True
         cmdRefund.Enabled = True
         txtRefund.Enabled = True

      Case "Nothing"

         optP128.Enabled = False
         'optP128.value = False
         cmdP128.Enabled = False
         txtP128.Enabled = False

         optPay.Enabled = False
         'optPay.value = False
         cmdPay.Enabled = False
         txtPay.Enabled = False

         optRefund.Enabled = False
         'optRefund.value = False
         cmdRefund.Enabled = False
         txtRefund.Enabled = False

         txtReason.Enabled = chkCancel.Enabled

   End Select
      
   '      If pData <> "Nothing" Then
   '         txtP128.Text = ""
   '         txtPay.Text = ""
   '         txtRefund.Text = ""
   '         If Not m_301_FLAG = "301" Then mRefNo = ""
   '      End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableNewRequest")
   Err.Raise gErrhandler.LastErrNo, "SetEnableNewRequest", gErrhandler.LastErrMsg
End Sub

Private Function UpdTaxDocNo() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD    As Long
   Dim rcode    As Long
   Dim Rowcount As Long
   Dim sData    As String
   Dim pData()  As String
   Dim i        As Long
   Dim pCode    As String
   Dim pMsg     As String
   UpdTaxDocNo = False
   If mCArrayMain.ItemCount > 0 Then mCArrayMain.Clear

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mREQ_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_UpdTaxDocNo", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   UpdTaxDocNo = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdTaxDocNo")
   Err.Raise gErrhandler.LastErrNo, "UpdTaxDocNo", gErrhandler.LastErrMsg
End Function


Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD    As Long
   Dim rcode    As Long
   Dim Rowcount As Long
   Dim sData    As String
   Dim pData()  As String
   Dim i        As Long
   Dim pCode    As String
   Dim pMsg     As String
   UpdateData = False
   If mCArrayMain.ItemCount > 0 Then mCArrayMain.Clear

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", Trim$(txtReqNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_ID", mREQ_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_OTH_NO", mREQ_OTH_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE", Trim$(DateDMY2YMD(mskDate.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_TYPE", mREQ_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", mStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REASON", Trim$(txtReason.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_TIME_FLAG", sFIRST_TIME_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_REQ_NO", Trim$(txtRefReq.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_TAX_AMT", UnFormat_Number(Trim$(txtTax.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_REQ_AMT", UnFormat_Number(Trim$(txtReqAmt.Text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_NAME", Trim$(cboCreateName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_POS", Trim$(txtCreatePos.Text)) Then GoTo BEFORE_EXIT
   If optP128.value Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_REF_DOC_NO", sRealF128No) Then GoTo BEFORE_EXIT
   End If
   If optPay.value Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_REF_DOC_NO", txtPay.Text) Then GoTo BEFORE_EXIT
   End If
   If optRefund.value Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_REF_DOC_NO", txtRefund.Text) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", txtReqNo.Text) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_UpdRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   
   UpdateData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "Update", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle

   ValidateData = False
    
   If Not Validate_Date(mskDate.Text, True, , "วันที่ขอเบิก") Then GoTo BEFORE_EXIT

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateInsert() As Boolean
   On Error GoTo ErrHandle
   
   ValidateInsert = False

   If Not Validate_Date(mskDate.Text, True, , "วันที่ขอเบิก") Then
      mLock.UnlockUI
      If mskDate.Enabled And mskDate.Visible Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(ThaiDate(mInputDate), mskDate.Text) < 0 Then
      If NewRequest_Flag Then
         If DateCompare(ThaiDate(mInputDate), mskDate.Text) < 0 Then
            Call GetResMsg(0, "วันที่ขอเบิกต้องไม่น้อยกว่าวันที่อ้างอิงฎีกา", , vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
      Else
         Call GetResMsg(0, "วันที่ขอเบิกต้องไม่น้อยกว่าวันที่บันทึกใบสำคัญ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If mskDate.Enabled And mskDate.Visible Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If gUser.ORG_CENTER = "N" Then
      If Not AccValidate_Lengh(txtReqNo.Text, "เลขที่ฎีกา", 10, 10, True, True) Then
         mLock.UnlockUI
         If txtReqNo.Enabled Then txtReqNo.SetFocus
         GoTo BEFORE_EXIT
      End If
'   End If
   
   If optNewRefReq.value And txtRefReq.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อ้างอิงฎีกา", " "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mVL_ID) = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่เอกสารใบสำคัญ", " กรุณาเลือกเอกสารอ้างอิง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If optFirstTime.value Then
      mFIRST_TIME_FLAG = "Y"
   ElseIf optNewRefReq.value Then
      mFIRST_TIME_FLAG = "N"
   End If
   
   If Not (mFIRST_TIME_FLAG = "Y" Or mFIRST_TIME_FLAG = "N") Then GoTo BEFORE_EXIT

   If optType1.value Then
      mREQ_TYPE = "1"
   ElseIf optType2.value Then
      mREQ_TYPE = "2"
   End If

   If Not (Trim$(mREQ_TYPE) = "1" Or Trim$(mREQ_TYPE) = "2") Then GoTo BEFORE_EXIT
   
   If optP128.value Then
      mREQ_REF = "1"
   ElseIf optPay.value Then
      mREQ_REF = "2"
   ElseIf optRefund.value Then
      mREQ_REF = "3"
   End If
   
   If Not (Trim$(mREQ_REF) = "1" Or Trim$(mREQ_REF) = "2" Or Trim$(mREQ_REF) = "3") Then GoTo BEFORE_EXIT
    
   If grdData.Rowcount = 0 Then
      Call GetResMsg(0, "ข้อมูลรายละเอียดการขอเบิกเงินไม่ถูกต้อง กรุณาระบุเลขที่เอกสารอ้างอิงใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
      If optP128.value Then
         If txtP128.Enabled Then
            mLock.UnlockUI
            txtP128.SetFocus
         End If
      ElseIf optPay.value Then
         If txtPay.Enabled Then
            mLock.UnlockUI
            txtPay.SetFocus
         End If
      ElseIf optRefund.value Then
         If txtRefund.Enabled Then
            mLock.UnlockUI
            txtRefund.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
 
   If Not AccValidate_Lengh(cboCreateName.Text, "ผู้จัดทำ", 1, 100, True) Then
      mLock.UnlockUI
      If cboCreateName.Enabled Then cboCreateName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtCreatePos.Text, "ตำแหน่ง", 1, 100, True) Then
      mLock.UnlockUI
      If txtCreatePos.Enabled Then txtCreatePos.SetFocus
      GoTo BEFORE_EXIT
   End If
 
   Dim clsV As clsValidateCboOfficer
   Set clsV = New clsValidateCboOfficer
   Call clsV.AddCombo(cboCreateName)
   If Not clsV.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateInsert = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateInsert")
   Err.Raise gErrhandler.LastErrNo, "ValidateInsert", gErrhandler.LastErrMsg
End Function

Private Function ValidateReqId() As Boolean
   On Error GoTo ErrHandle

   ValidateReqId = False
   
   If Trim$(mREQ_ID) Then GoTo BEFORE_EXIT

   ValidateReqId = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateReqId")
   Err.Raise gErrhandler.LastErrNo, "ValidateReqId", gErrhandler.LastErrMsg
End Function

Private Function ValidateUpdate() As Boolean
   On Error GoTo ErrHandle

   ValidateUpdate = False

   If Trim$(mREQ_ID) = "" Then GoTo BEFORE_EXIT
   
   mREQ_OTH_NO = Trim$(txtRefOther.Text)

   If Not Validate_Date(mskDate.Text, True, , "วันที่ขอเบิก") Then GoTo BEFORE_EXIT
   
   If Not Validate_Date_FromTo(ThaiDate(sDOC_RECEIVE_DATE), mskDate.Text, "วันที่บันทึกใบสำคัญ", "วันที่ขอเบิก") Then
      mLock.UnlockUI
      If mskDate.Enabled And mskDate.Visible Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If DateCompare(ThaiDate(sDOC_RECEIVE_DATE), mskDate.Text) < 0 Then
      Call GetResMsg(0, "วันที่ขอเบิกต้องไม่น้อยกว่าวันที่บันทึกใบสำคัญ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate.Enabled And mskDate.Visible Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mREQ_DATE = DateDMY2YMD(mskDate.Text)

   If optType1.value Then
      mREQ_TYPE = "1"
   ElseIf optType2.value Then
      mREQ_TYPE = "2"
   End If

   If Not (Trim$(mREQ_TYPE) = "1" Or Trim$(mREQ_TYPE) = "2") Then GoTo BEFORE_EXIT

   If chkCancel.value = vbUnchecked Then
      mStatus = "Y"
   Else
      mStatus = "N"
   End If
   
   If Not AccValidate_Lengh(cboCreateName.Text, "ผู้จัดทำ", 1, 100, True) Then
      mLock.UnlockUI
      If cboCreateName.Enabled Then cboCreateName.SetFocus
      GoTo BEFORE_EXIT
   End If
   Dim clsV As clsValidateCboOfficer
   Set clsV = New clsValidateCboOfficer
   Call clsV.AddCombo(cboCreateName)
   If Not clsV.Validate Then
      GoTo BEFORE_EXIT
   End If
 
   If Not AccValidate_Lengh(txtCreatePos.Text, "ตำแหน่ง", 1, 100, True) Then
      mLock.UnlockUI
      If txtCreatePos.Enabled Then txtCreatePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mStatus = "N" And (Trim$(txtReason.Text) = "") Then
      mLock.UnlockUI
      Call GetResMsg(0, GetMsg(Missing_Data, "เหตุผลที่ยกเลิก", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      If txtReason.Enabled And txtReason.Visible Then
         txtReason.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mUSER_NAME = gUser.UserName
   
   ValidateUpdate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateUpdate")
   Err.Raise gErrhandler.LastErrNo, "ValidateUpdate", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount    As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth  As Long
   
   m_TotalWidth = 27
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขอเบิก", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ภาษีมูลค่าเพิ่ม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าสินค้าหรือบริการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ภาษีหัก ณ ที่จ่าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าปรับหักผลักส่ง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินขอเบิก", 3, jgexAlignRight)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArrayMain.Init(COl_OUTPUT2.count)
   Call mCGridEXMain.InitObject(grdData, mCArrayMain, , False)
   
   mCGridEXMain.AutoSortColumn = False
   mCGridEXMain.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGridDetail()
   On Error GoTo ErrHandle
   Dim m_ColCount    As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth  As Long

   m_TotalWidth = 20
   Call Grid_Init_Default(GridEX1, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี GFMIS", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 10, jgexAlignRight)
   
   Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth, 300)

   Call mCArraySub.Init(COL_DETAIL_GRID.count)
   Call mCGridEXSub.InitObject(GridEX1, mCArraySub, , False)
      
   mCGridEXSub.AutoSortColumn = False
   mCGridEXSub.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGridDetail")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "การขอเบิกเงิน"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Initial
   Call ClearAll
   Call SetMode(Me, iMode)
   Call SetEnableOptionReqType(False)
   Call SetEnableOption(False)
   Call SetEnableNewRequest(False)
   Call SetEnableDetail(False)
   Call SetEnableFieldNewReq(False)
   Call SetEnableType("Nothing")
   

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
         frm2.P_DOC_TYPE = "A105"
         frm2.P_DOC_ID = mREQ_ID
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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEXMain = New CGridEX
   Set mCArrayMain = New CgrdArray
   Set mCGridEXSub = New CGridEX
   Set mCArraySub = New CgrdArray
   
   Me.tag = SCREEN_ID

   cboCreateName.Clone = gCboOfficer
   cboCreateName.LockLevel = cbsOffice

   mskOrgId.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mClsOrg.ORG_ID = gUser.ORG_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT_F301"
'   cmdPrint2.tag = "PRINT_F302"
   cmdSearch.tag = "SEARCH"
   cmdSave.tag = "SAVE"
   cmdOpenForm364.tag = "TAG"
   sFIRST_TIME_FLAG = "Y"
   NewRequest_Flag = False
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call initGridDetail
   Call mCArraySub.Init(COL_DETAIL_GRID.count)
   
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   
   cmdDetail.Visible = False
   cmdDetail.Enabled = False
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetEnableOptionReqType(False)
   Call SetEnableOption(False)
   Call SetEnableNewRequest(False)
   Call SetEnableDetail(False)
   Call SetEnableFieldNewReq(False)
   Call SetEnableType("Nothing")
   txtReason.Enabled = False
   cmdPrint.Enabled = False
'   cmdPrint2.Enabled = False
   mskOrgId.Enabled = False
   cmdFind.Enabled = False
   If m_301_FLAG = "301" Then
      iMode = Add
      Call SetMode(Me, iMode)
      Call SetEnableOptionReqType(True)
      Call SetEnableNewRequest(True)
      Call SetEnableDetail(True)
      chkCancel.Enabled = False
      If gUser.ORG_CENTER = "Y" Then
         Call SetEnableOptionReqType(True)
      Else
         Call SetEnableOptionReqType(False)
      End If
      'optP128.Enabled = True
      optFirstTime.value = True
      If mRefType = "1" Or mRefType = "2" Or mRefType = "3" Or mRefType = "6" Then
         Call SetEnableType("P128")
         txtP128.Text = mRefNo
      ElseIf mRefType = "4" Then
         Call SetEnableType("Pay")
         txtPay.Text = mRefNo
      ElseIf mRefType = "5" Then
         Call SetEnableType("Refund")
         txtRefund.Text = mRefNo
      End If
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEXMain = Nothing
   Set mCArrayMain = Nothing
   Set mCGridEXSub = Nothing
   Set mCArraySub = Nothing
   Set frmACCS302 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCreateName_Change()
   On Error GoTo ErrHandle
   Call CreateNameChangeGetCreatePos
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCreateName_Click()
   On Error GoTo ErrHandle
   Call CreateNameChangeGetCreatePos
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCreateName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCancel_Click()
   On Error GoTo ErrHandle

   If chkCancel.value = 1 Or chkCancel.value = 2 Then
      chkCancel.ForeColor = &HFF0000
      txtReason.Text = mREASON
      txtReason.Enabled = True
      
      mLock.UnlockUI
      If txtReason.Enabled And txtReason.Visible Then
         txtReason.SetFocus
      End If
   Else
      chkCancel.ForeColor = &H0&
      txtReason.Enabled = False
      mREASON = Trim$(txtReason.Text)
      txtReason.Text = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle

   Dim obj As control

   iMode = Add
   Call ClearAll
   Call SetMode(Me, iMode)
   Call SetEnableOptionReqType(True)
   Call SetEnableNewRequest(True)
   Call SetEnableDetail(True)
   chkCancel.Enabled = False
   Call SetEnableType("Type1_P128")
  
   If gUser.ORG_CENTER = "Y" Then
      optType1.value = True
   Else
      optType2.value = True
   End If
   optP128.Enabled = True
   optFirstTime.value = True
   cmdOpenForm364.Visible = False
   chkCancel.value = 0
   mskOrgId.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mClsOrg.ORG_ID = gUser.ORG_ID
   cmdDetail.Visible = False
   cmdDetail.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate)
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus
   
   If CheckFull Then
      If Not ValidateData Then GoTo BEFORE_EXIT
   End If
   
   Call GetForRequestAfterReqDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   Dim i As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      iMode = Initial
      Call SetMode(Me, iMode)
      Call ClearAll
      chkCancel.value = 0
   ElseIf iMode = edit Then
      If Not LoadGetRequest Then GoTo BEFORE_EXIT
      iMode = Ready
      Call SetMode(Me, iMode)
      If txtTranferDate.Text <> "" Then
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
      Else
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
      End If
      
      
      txtReason.Enabled = False
      
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      
'      If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'         cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'      Else
'         cmdPrint2.Enabled = False
'      End If
   End If
   Call SetEnableFieldNewReq(False)
   '   optFirstTime.value = True
   Call SetEnableOption(False)
   Call SetEnableNewRequest(False)
   Call SetEnableOptionReqType(False)
   Call SetEnableDetail(False)
   Call SetEnableType("Nothing")
   cmdOpenForm364.Visible = True
   NewRequest_Flag = False
   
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

   iMode = edit
   Call SetMode(Me, iMode)
   Call SetEnableType("Nothing")
   Call SetEnableDetail(True)

   Call SetEnableOptionReqType(True)
   cmdOpenForm364.Visible = False
   If val(Unformat_Money(txtTax.Text)) <> 0 Then txtTax.Enabled = True
    
   If chkCancel.value <> 0 Then
      'chkCancel.value = 1
      chkCancel.ForeColor = &HFF0000
      txtReason.Enabled = True
   End If
   cmdDetail.Visible = False
   cmdDetail.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

Private Sub cmdFind_Click()
   On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgId, txtOrgName, mClsOrg)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOpenForm364_Click()
   On Error GoTo ErrHandle
   Dim frm      As frmACCS364
   Dim sOrgCode As String
   Set frm = New frmACCS364
   
   If Not Trim$(txtReqNo.Text) = "" Then frm.p_REG_NO = txtReqNo.Text
   If Not Trim$(txtP128.Text) = "" Then frm.p_REF_NO = txtP128.Text
   If Not Trim$(txtPay.Text) = "" Then frm.p_REF_NO = txtPay.Text
   If Not Trim$(txtRefund.Text) = "" Then frm.p_REF_NO = txtRefund.Text
   frm.P_ORG_ID = gUser.ORG_ID
   Call Openform_Child(frm, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOpenForm364_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdP128_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Dim sOrgCode As String
   Dim frm As frmACCS302_1
   Set frm = New frmACCS302_1

   If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   frm.Show vbModal
   If Not frm.SelectCancel Then
      mRefNo = frm.gDocNo
      txtP128.Text = mRefNo
      mInputDate = frm.gDocDate

      mRefId = frm.gRefId
      mRefType = frm.gRefType
      mVL_ID = frm.gVlId
      mPAY_PERIOD_NO = frm.gPayPeriodNo
      sDebitReqType = frm.gDebitReqType
      mLock.UnlockUI
      If txtP128.Enabled Then txtP128.SetFocus
      If CheckFull Then
         If Not ValidateData Then GoTo BEFORE_EXIT
         If Not LoadGetForRequest Then GoTo BEFORE_EXIT
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'         If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'            cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'         Else
'            cmdPrint2.Enabled = False
'         End If
      End If
      
      If sDebitReqType <> "" Then
            If sDebitReqType = "1" Then
                  optType1.value = True
                  optType2.value = False
            ElseIf sDebitReqType = "2" Then
                  optType1.value = False
                  optType2.value = True
            End If

            Call SetEnableOptionReqType(False)
      Else
            If gUser.ORG_CENTER = "Y" Then
               Call SetEnableOptionReqType(True)
            Else
               optType2.value = True
               Call SetEnableOptionReqType(False)
            End If
      End If
   End If

BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPay_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Dim sOrgCode As String
   Dim frm As frmACCS302_2
   Set frm = New frmACCS302_2

   If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   frm.Show vbModal
   If Not frm.SelectCancel Then
      mRefNo = frm.gDocNo
      txtPay.Text = mRefNo
      mInputDate = frm.gDocDate

      mRefId = frm.gRefId
      mRefType = frm.gRefType
      mVL_ID = frm.gVlId
      sDebitReqType = frm.gDebitReqType
      mLock.UnlockUI
      If txtPay.Enabled Then txtPay.SetFocus
      If CheckFull Then
         If Not ValidateData Then GoTo BEFORE_EXIT
         If Not LoadGetForRequest Then GoTo BEFORE_EXIT
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'         If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'            cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'         Else
'            cmdPrint2.Enabled = False
'         End If
      End If
      
      If sDebitReqType <> "" Then
            If sDebitReqType = "1" Then
                  optType1.value = True
                  optType2.value = False
            ElseIf sDebitReqType = "2" Then
                  optType1.value = False
                  optType2.value = True
            End If

            Call SetEnableOptionReqType(False)
      Else
      '14/02/2562
          '  If gUser.ORG_CENTER = "Y" Then
               Call SetEnableOptionReqType(True)
           ' Else
            '    optType2.value = True
            '    Call SetEnableOptionReqType(False)
         '   End If
      End If
      
   End If

BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdPrint2_Click()
'   On Error GoTo ErrHandle
'   Dim mErrCode As Long
'   Dim rpt      As clsReport
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'   Load frmPreview
'   Set rpt = New clsRptACCF302
'   Call rpt.AddParam("1", "SRH_OPTION")
'   Call rpt.AddParam(mREQ_ID, "REQ_ID")
'   Call rpt.AddParam(mClsOrg.ORG_ID, "ORG_ID")
'   Call rpt.AddParam(Trim$(txtReqNo.Text), "FROM_REQ_NO")
'   Call rpt.AddParam(Trim$(txtReqNo.Text), "TO_REQ_NO")
'   Call rpt.AddParam("", "PRINT_COPY_ONLY")
'
'   Set rpt.VSPrinter = frmPreview.mSVSP
'   If Not rpt.Previews(mErrCode) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   Call Openform_Child(frmPreview, frmMain.hwnd, True)
'
'BEFORE_EXIT:
'   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
'   If Not rpt Is Nothing Then Set rpt = Nothing
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint2_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle
   Dim mErrCode As Long
   Dim rpt      As clsReport
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Load frmPreview
   Set rpt = New clsRptACCF301
   Call rpt.AddParam(mClsOrg.ORG_ID, "ORG_ID")
   Call rpt.AddParam(Trim$(txtReqNo.Text), "FROM_REQ_NO")
   Call rpt.AddParam(Trim$(txtReqNo.Text), "TO_REQ_NO")
   
   Set rpt.VSPrinter = frmPreview.mSVSP
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
      
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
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

Private Sub cmdRefund_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Dim sOrgCode As String
   Dim frm As frmACCS302_3
   Set frm = New frmACCS302_3

   If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   frm.Show vbModal
   If Not frm.SelectCancel Then
      mRefNo = frm.gDocNo
      txtRefund.Text = mRefNo
      mInputDate = frm.gDocDate
      'sDOC_RECEIVE_DATE = frm.gDocDate
      
      mRefId = frm.gRefId
      mRefType = frm.gRefType
      mVL_ID = frm.gVlId
      sDebitReqType = frm.gDebitReqType
      mLock.UnlockUI
      If txtPay.Enabled Then txtPay.SetFocus
      If CheckFull Then
         If Not ValidateData Then GoTo BEFORE_EXIT
         If Not LoadGetForRequest Then GoTo BEFORE_EXIT
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'         If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'            cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'         Else
'            cmdPrint2.Enabled = False
'         End If
      End If

      If sDebitReqType <> "" Then
         If sDebitReqType = "1" Then
            optType1.value = True
            optType2.value = False
         ElseIf sDebitReqType = "2" Then
            optType1.value = False
            optType2.value = True
         End If

         Call SetEnableOptionReqType(False)
      Else
         optType2.value = True
         Call SetEnableOptionReqType(True)
      End If
   End If
   '14/02/2562
   ' If gUser.ORG_CENTER = "Y" Then
    '    Call SetEnableOptionReqType(True)
  '  Else
    '    optType2.value = True
    '    Call SetEnableOptionReqType(False)
 '   End If

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRefund_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   Dim i As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If iMode = Add Then
      
      If Not ValidateInsert Then GoTo BEFORE_EXIT
      If Not InsertData Then GoTo BEFORE_EXIT
      NewRequest_Flag = False
      iMode = Ready
      If Not LoadGetRequest Then GoTo BEFORE_EXIT
      Call SetMode(Me, iMode)
   ElseIf iMode = edit Then
      If Not ValidateUpdate Then GoTo BEFORE_EXIT
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode = Ready
      If Not LoadGetRequest Then GoTo BEFORE_EXIT
      Call SetMode(Me, iMode)
      txtReason.Enabled = False
      mREASON = ""
   End If
   
   Call SetEnableOption(False)
   Call SetEnableNewRequest(False)
   Call SetEnableOptionReqType(False)
   Call SetEnableDetail(False)
   Call SetEnableType("Nothing")
   Call SetEnableFieldNewReq(False)
   NewRequest_Flag = False
   
   cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
   cmdOpenForm364.Visible = True
   
'   If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'      cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'   Else
'      cmdPrint2.Enabled = False
'   End If
   
BEFORE_EXIT:
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchReq_Click()
   On Error GoTo ErrHandle
   Dim frm      As frmACCS302s
   Dim sOrgCode As String
   
   Dim i        As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS302s
   frm.P_STATUS_N = True
   frm.P_SERVICE_OPTION = "R"
   frm.Show vbModal
   If Not frm.SelectCancel Then
   
      txtRefReq.Text = frm.gREQ_NO
      mREQ_ID = frm.gREQ_ID
      '27/2/2562
      mInputDate = frm.gDOC_DATE
      'sDOC_RECEIVE_DATE = frm.gDOC_DATE
      sFIRST_TIME_FLAG = "N"
      NewRequest_Flag = True
      sREF_REQ_ID = frm.gREQ_ID
      mPAY_PERIOD_NO = frm.gPayPeriodNo
      
      If frm.gREQ_REF = REQ_REF_F128 Then
         optP128.value = True
         txtP128.Text = frm.gREF_DOC_NO

         optPay.value = False
         txtPay.Text = ""

         optRefund.value = False
         txtRefund.Text = ""
      ElseIf frm.gREQ_REF = REQ_REF_VOUCHER Then
         optP128.value = False
         txtP128.Text = ""

         optPay.value = True
         txtPay.Text = frm.gREF_DOC_NO

         optRefund.value = False
         txtRefund.Text = ""
      ElseIf frm.gREQ_REF = REQ_REF_WITHDRAW Then
         optP128.value = False
         txtP128.Text = ""

         optPay.value = False
         txtPay.Text = ""

         optRefund.value = True
         txtRefund.Text = frm.gREF_DOC_NO
      End If

      If mskDate.Text <> gConstMskDate Then
         Call LoadGetForRequestByRefReqId
      End If

      fraRef.Enabled = True
      mLock.UnlockUI
      If txtRefReq.Enabled Then txtRefReq.SetFocus
       
      Call SetEnableOption(False)
      If mREQ_REF = REQ_REF_F128 Then
         Call SetEnableOptionReqType(False)
      Else
         Call SetEnableOptionReqType(False)
      End If
      Call SetEnableType("Nothing")
   
   End If
   
BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   Dim frm As frmACCS302s
   Dim sOrgCode As String
   Dim i As Long

   If Not mLock.LockUI Then Exit Sub
   Set frm = New frmACCS302s
   Load frm

   frm.Show vbModal

   If Not frm.SelectCancel Then
      mREQ_ID = frm.gREQ_ID
      mskOrgId.Text = Format_Org(Unformat_Org(frm.gORG_CODE))
      txtOrgName.Text = frm.gORG_NAME
      mClsOrg.ORG_ID = frm.gORG_ID
      If Not LoadGetRequest Then GoTo BEFORE_EXIT:
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetEnableType("Nothing")
       If txtTranferDate.Text <> "" Then
         cmdDetail.Visible = True
         cmdDetail.Enabled = True
      Else
         cmdDetail.Visible = False
         cmdDetail.Enabled = False
      End If
      If gUser.ORG_ID <> mClsOrg.ORG_ID Then cmdEdit.Enabled = False
      If gUser.ORG_ID <> mClsOrg.ORG_ID Then cmdDelete.Enabled = False
      If Len(txtLoadFileDate.Text) > 0 Then cmdEdit.Enabled = False
      If Len(txtLoadFileDate.Text) > 0 Then cmdDelete.Enabled = False

      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'      If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'         cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'      Else
'         cmdPrint2.Enabled = False
'      End If
   End If

BEFORE_EXIT:
   Unload frm
   If Not frm Is Nothing Then Set frm = Nothing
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

'Private Sub mskDate_Change()
'On Error GoTo ErrHandle
'   If mskDate.Text = gConstMskDate Then
'      GoTo BEFORE_EXIT
'   End If
'
''   If Not NewRequest_Flag Then
'      If CheckFull Then
'      'If True Then
'         If Not ValidateData Then GoTo BEFORE_EXIT
'         'If cmdAdd.Enabled = False And optFirstTime.value And cmdEdit.Visible = False Then
'         If iMode = Add Then 'And optFirstTime.value Then
'            If optP128.value Then
'               If Not LoadListForRequest(REQ_REF_F128, txtP128.Text) Then
'                  mLock.UnlockUI
'                  If txtP128.Enabled And txtP128.Visible Then
'                     txtP128.SetFocus
'                  End If
'                  GoTo BEFORE_EXIT
'               End If
'            ElseIf optPay.value Then
'               If Not LoadListForRequest(REQ_REF_VOUCHER, txtPay.Text) Then
'                  mLock.UnlockUI
'                  If txtPay.Enabled And txtPay.Visible Then
'                     txtPay.SetFocus
'                  End If
'                  GoTo BEFORE_EXIT
'               End If
'            ElseIf optRefund.value Then
'               If Not LoadListForRequest(REQ_REF_WITHDRAW, txtRefund.Text) Then
'                  mLock.UnlockUI
'                  If txtRefund.Enabled And txtRefund.Visible Then
'                     txtRefund.SetFocus
'                  End If
'                  GoTo BEFORE_EXIT
'               End If
'            End If
'
'            If Len(Trim$(txtRefReq.Text)) > 0 Then
'               If Not LoadGetForRequestByRefReqId() Then GoTo BEFORE_EXIT
'               Call SetEnableOptionReqType(False)
'               Call SetEnableOption(False)
'               Call SetEnableType("Nothing")
'            Else
'               If Not LoadGetForRequest Then GoTo BEFORE_EXIT
'            End If
'
'
'         End If
'      End If
''   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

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

Private Sub mskDate_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sServiceOption As String

   If mskDate.Text = gConstMskDate Then
      GoTo BEFORE_EXIT
   End If

   If KeyAscii = 13 Then
      If CheckFull Then

         If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
            mLock.UnlockUI
            If mskDate.Enabled Then mskDate.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If iMode = Add Then 'And optFirstTime.value Then
            If optP128.value Then
               If Not AccValidate_Lengh(txtP128.Text, "เลขที่ พ.1-28/สัญญา", 1, 20, True, True) Then
                  mLock.UnlockUI
                  If Not txtP128.Enabled Then txtP128.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
'              ---------------------------------------------------
'               If mFIRST_TIME_FLAG = CONST_FIRST_REQUEST Then
'                  sServiceOption = CONST_FIRST_REQUEST
'               Else
'                  sServiceOption = CONST_NEW_REQUEST
'               End If
'              ---------------------------------------------------

               If Not LoadListForRequest(REQ_REF_F128, txtP128.Text, sFIRST_TIME_FLAG) Then
                  mLock.UnlockUI
                  If txtP128.Enabled And txtP128.Visible Then
                     txtP128.SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
               
               If Len(Trim$(txtRefReq.Text)) > 0 Then
                  If Not LoadGetForRequestByRefReqId() Then GoTo BEFORE_EXIT
               Else
                  If Not LoadGetForRequest Then GoTo BEFORE_EXIT
               End If
               
            ElseIf optPay.value Then
               If Not AccValidate_Lengh(txtPay.Text, "เลขที่ใบสำคัญจ่าย", 1, 20, True, True) Then
                  mLock.UnlockUI
                  If txtPay.Enabled Then txtPay.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
               If Not LoadListForRequest(REQ_REF_VOUCHER, txtPay.Text) Then
                  mLock.UnlockUI
                  If txtPay.Enabled And txtPay.Visible Then
                     txtPay.SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
               
               If Len(Trim$(txtRefReq.Text)) > 0 Then
                  If Not LoadGetForRequestByRefReqId() Then GoTo BEFORE_EXIT
               Else
                  If Not LoadGetForRequest(txtPay.Text) Then GoTo BEFORE_EXIT
               End If
               
            ElseIf optRefund.value Then
               If Not AccValidate_Lengh(txtRefund.Text, "เลขที่บันทึกขอถอนคืนเงิน", 1, 20, True, True) Then
                  mLock.UnlockUI
                  If txtPay.Enabled Then txtPay.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
               If Not LoadListForRequest(REQ_REF_WITHDRAW, txtRefund.Text) Then
                  mLock.UnlockUI
                  If txtRefund.Enabled And txtRefund.Visible Then
                     txtRefund.SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
               
               If Len(Trim$(txtRefReq.Text)) > 0 Then
                  If Not LoadGetForRequestByRefReqId() Then GoTo BEFORE_EXIT
                  Call SetEnableOptionReqType(False)
                  Call SetEnableOption(False)
                  Call SetEnableType("Nothing")
                  
               Else
                  If Not LoadGetForRequest(txtRefund.Text) Then GoTo BEFORE_EXIT
               End If
               
            End If
         End If
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'         If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'            cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'         Else
'            cmdPrint2.Enabled = False
'         End If
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optFirstTime_Click()
   On Error GoTo ErrHandle
   Dim obj As control
   
   Call ClearGrid
   Call ClearDetail
   
   sREF_REQ_ID = ""

   If optType1.value Then
      optP128.value = True
      optP128.Enabled = True
   Else
      optP128.value = True
      optP128.Enabled = True
      optPay.Enabled = True
      optRefund.Enabled = True
   End If
   If optP128.value Then
      Call SetEnableType("P128")
   ElseIf optPay.value Then
      Call SetEnableType("Pay")
   ElseIf optRefund.value Then
      Call SetEnableType("Refund")
   End If
      
   txtRefReq.Text = ""
   sFIRST_TIME_FLAG = "Y"
   
   fraRef.Enabled = True
   NewRequest_Flag = False
   Call SetEnableOptionReqType(True)
   Call SetEnableFieldNewReq(False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optFirstTime_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optFirstTime_MouseUp(Button As Integer, _
                                 Shift As Integer, _
                                 x As Single, _
                                 Y As Single)
   'On Error GoTo ErrHandle
   'Dim obj As control
   '
   '   Call ClearGrid
   '   Call ClearDetail
   '
   '   If optType1.value Then
   '      optP128.Enabled = True
   '   Else
   '      optP128.Enabled = True
   '      optPay.Enabled = True
   '      If gUser.ORG_CENTER = "Y" Then optRefund.Enabled = True
   '   End If
   '   If optP128.value Then
   '      Call SetEnableType("P128")
   '   ElseIf optPay.value Then
   '      Call SetEnableType("Pay")
   '   ElseIf optRefund.value Then
   '      Call SetEnableType("Refund")
   '   End If
   '
   '   txtRefReq.Text = ""
   '   sFIRST_TIME_FLAG = "Y"
   '   fraRef.Enabled = True
   '   NewRequest_Flag = False
   '   Call SetEnableOptionReqType(True)
   '   Call SetEnableFieldNewReq(False)
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "optFirstTime_MouseUp")
   '   MsgBox gErrhandler.LastErrMsg
   '   If Not gErrhandler.WriteErrorStackTrace() Then
   '      MsgBox gErrhandler.ErrorStack
   '   End If
End Sub

Private Sub optNewRefReq_Click()
   On Error GoTo ErrHandle
   If iMode <> Add Then Exit Sub
   
   sREF_REQ_ID = ""
   
   fraRef.Enabled = False
   txtP128.Text = ""
   txtPay.Text = ""
   txtRefund.Text = ""
   txtRefReq.Text = ""

   Call ClearDetail
   Call ClearGrid
   
   Call SetEnableFieldNewReq(True)
   Call SetEnableOptionReqType(False)
   Call SetEnableOption(False)
   Call SetEnableType("Nothing")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optNewRefReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optNewRefReq_MouseUp(Button As Integer, _
                              Shift As Integer, _
                              x As Single, _
                              Y As Single)
   'On Error GoTo ErrHandle
   '
   '   fraRef.Enabled = False
   '   txtP128.Text = ""
   '   txtPay.Text = ""
   '   txtRefund.Text = ""
   '   txtRefReq.Text = ""
   '
   '   Call ClearDetail
   '   Call ClearGrid
   '   Call SetEnableFieldNewReq(True)
   '   Call SetEnableOptionReqType(False)
   '   Call SetEnableOption(False)
   '   Call SetEnableType("Nothing")
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "optNewRefReq_MouseUp")
   '   MsgBox gErrhandler.LastErrMsg
   '   If Not gErrhandler.WriteErrorStackTrace() Then
   '      MsgBox gErrhandler.ErrorStack
   '   End If
End Sub

Private Sub optP128_Click()
   On Error GoTo ErrHandle
      
   '      If optType1.value = True Then
   '            optPay.value = False
   '            cmdPay.Enabled = False
   '            txtPay.Enabled = False
   '      Else
   Call SetEnableType("P128")
   '      End If
   Call ClearGrid
   Call ClearDetail
   Call ClearDocNo
   Call SetEnableOptionReqType(True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optP128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optP128_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
   'On Error GoTo ErrHandle
   '
   '      Call SetEnableType("P128")
   '      Call ClearGrid
   '      Call ClearDetail
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "optP128_MouseUp")
   '   MsgBox gErrhandler.LastErrMsg
   '   If Not gErrhandler.WriteErrorStackTrace() Then
   '      MsgBox gErrhandler.ErrorStack
   '   End If
End Sub

Private Sub optPay_Click()
   On Error GoTo ErrHandle

   If optType1.value = True Then
      Call SetEnableType("Type1_Pay")
   Else
      Call SetEnableType("Pay")
   End If

   Call ClearGrid
   Call ClearDetail
   Call ClearDocNo
   Call SetEnableOptionReqType(True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optPay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPay_MouseUp(Button As Integer, Shift As Integer, x As Single, Y As Single)
   'On Error GoTo ErrHandle
   '
   '   Call SetEnableType("Pay")
   '   Call ClearGrid
   '   Call ClearDetail
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "optPay_MouseUp")
   '   MsgBox gErrhandler.LastErrMsg
   '   If Not gErrhandler.WriteErrorStackTrace() Then
   '      MsgBox gErrhandler.ErrorStack
   '   End If
End Sub

Private Sub optRefund_Click()
   On Error GoTo ErrHandle

   If optType1.value = True Then
      Call SetEnableType("Type1_Refund")
   Else
         Call SetEnableType("Refund")
   End If

   Call ClearGrid
   Call ClearDetail
   Call ClearDocNo
   Call SetEnableOptionReqType(True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optRefund_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optRefund_MouseUp(Button As Integer, _
                              Shift As Integer, _
                              x As Single, _
                              Y As Single)
   'On Error GoTo ErrHandle
   '
   '   Call SetEnableType("Refund")
   '   Call ClearGrid
   '   Call ClearDetail
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "optRefund_MouseUp")
   '   MsgBox gErrhandler.LastErrMsg
   '   If Not gErrhandler.WriteErrorStackTrace() Then
   '      MsgBox gErrhandler.ErrorStack
   '   End If
End Sub

Private Sub optType1_Click()
   On Error GoTo ErrHandle

   Call SetEnableOption(False)
   If iMode = Add Then
      If txtPay.Text = "" And txtRefund.Text = "" Then
        Call SetEnableType("Type1_P128")
        optP128.Enabled = True
        optP128.value = True
      Else
         Call SetEnableOption(True)
      End If
   Else
'      Call SetEnableType("Nothing")
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optType1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optType1_MouseUp(Button As Integer, _
                             Shift As Integer, _
                             x As Single, _
                             Y As Single)
   'On Error GoTo ErrHandle
   '
   '   Call SetEnableOption(False)
   '   Call SetEnableType("P128")
   '   optP128.Enabled = True
   '   optP128.value = True
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "optType1_MouseUp")
   '   MsgBox gErrhandler.LastErrMsg
   '   If Not gErrhandler.WriteErrorStackTrace() Then
   '      MsgBox gErrhandler.ErrorStack
   '   End If
End Sub

Private Sub optType2_Click()
   On Error GoTo ErrHandle

   If optNewRefReq.value = False And iMode <> edit Then
      Call SetEnableOption(True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optType2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optType2_MouseUp(Button As Integer, _
                             Shift As Integer, _
                             x As Single, _
                             Y As Single)
   'On Error GoTo ErrHandle
   '
   '   Call SetEnableOption(True)
   '
   'BEFORE_EXIT:
   '   Exit Sub
   'ErrHandle:
   '   Call gErrhandler.LogError(MODULE_NAME, "optType2_MouseUp")
   '   MsgBox gErrhandler.LastErrMsg
   '   If Not gErrhandler.WriteErrorStackTrace() Then
   '      MsgBox gErrhandler.ErrorStack
   '   End If
End Sub

Private Sub txtP128_Change()
   On Error GoTo ErrHandle

   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP128_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP128_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not mLock.LockUI Then Exit Sub

   If Not AccValidate_Lengh(txtP128.Text, "เลขที่ พ.1-28/สัญญา", 1, 20, True, True) Then
      mLock.UnlockUI
      If Not txtP128.Enabled Then txtP128.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadListForRequest(REQ_REF_F128, txtP128.Text) Then
      mLock.UnlockUI
      If txtP128.Enabled And txtP128.Visible Then
         txtP128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If CheckFull Then
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not LoadGetForRequest() Then GoTo BEFORE_EXIT
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'      If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'         cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'      Else
'         cmdPrint2.Enabled = False
'      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP128_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPay_Change()
   On Error GoTo ErrHandle

   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPay_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPay_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not AccValidate_Lengh(txtPay.Text, "เลขที่ใบสำคัญจ่าย", 1, 20, True, True) Then
      mLock.UnlockUI
      If txtPay.Enabled Then txtPay.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadListForRequest(REQ_REF_VOUCHER, txtPay.Text) Then
      mLock.UnlockUI
      If txtPay.Enabled And txtPay.Visible Then
         txtPay.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If CheckFull Then
      
      If Not LoadGetForRequest(txtPay.Text) Then GoTo BEFORE_EXIT
      mRefType = "4"
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'      If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'         cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'      Else
'         cmdPrint2.Enabled = False
'      End If
   
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPay_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefReq_Change()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If
   
   If iMode <> Add Then Exit Sub
   
   Call ClearGrid
   Call ClearDetail
   
   txtP128.Text = ""
   txtPay.Text = ""
   txtRefund.Text = ""
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefReq_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefReq_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If Not AccValidate_Lengh(txtRefReq.Text, "เลขที่ฎีกาที่อ้างอิง", 1, 20, True, True) Then
      mLock.UnlockUI
      If txtRefReq.Enabled Then txtRefReq.SetFocus
      GoTo BEFORE_EXIT
   Else
      If mskDate.Text <> gConstMskDate Then
         Call LoadGetForRequestByRefReqId
      End If
   End If
   If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   fraRef.Enabled = True
   mLock.UnlockUI
   If txtRefReq.Enabled Then txtRefReq.SetFocus
   If mREQ_REF = REQ_REF_F128 Then
      Call SetEnableOptionReqType(False)
   Else
      Call SetEnableOptionReqType(False)
   End If
   Call SetEnableType("Nothing")

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefReq_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefund_Change()
   On Error GoTo ErrHandle

   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefund_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefund_KeyPress(KeyAscii As Integer)
   On Error GoTo ErrHandle

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not AccValidate_Lengh(txtRefund.Text, "เลขที่บันทึกขอถอนคืนเงิน", 1, 20, True, True) Then
      mLock.UnlockUI
      If txtPay.Enabled Then txtPay.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Date(mskDate.Text, "วันที่ขอเบิก", True, True, True) Then
      mLock.UnlockUI
      If mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadListForRequest(REQ_REF_WITHDRAW, txtRefund.Text) Then
      mLock.UnlockUI
      If txtRefund.Enabled And txtRefund.Visible Then
         txtRefund.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If CheckFull Then
      'If Not ValidateData Then GoTo BEFORE_EXIT
      mRefType = "5"
      If Not LoadGetForRequest(txtRefund.Text) Then GoTo BEFORE_EXIT
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
'      If val(txtTax.Text) + val(sREF_REQ_TOTAL_TAX_AMT) <> 0 Then
'         cmdPrint2.Enabled = cBoolTag(cmdPrint2.tag)
'      Else
'         cmdPrint2.Enabled = False
'      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRefund_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change()
   On Error GoTo ErrHandle

   If Trim$(txtReqNo.Text) = "" Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTax_Change()
  On Error GoTo ErrHandle
   Dim totReqAmt As Double
   If iMode = Add Or iMode = edit Then
      totReqAmt = val(Unformat_Money(txtTotalAmt.Text)) - val(Unformat_Money(txtTax.Text)) - val(Unformat_Money(txtFine.Text))
      txtReqAmt.Text = Format_Money(str(totReqAmt))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTax_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTax_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtTax)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTax_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTax_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim totReqAmt As Double
   If iMode = Add Or iMode = edit Then
      totReqAmt = val(Unformat_Money(txtTotalAmt.Text)) - val(Unformat_Money(txtTax.Text)) - val(Unformat_Money(txtFine.Text))
      txtReqAmt.Text = Format_Money(str(totReqAmt))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTax_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
