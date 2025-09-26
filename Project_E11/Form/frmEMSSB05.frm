VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB05 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7380
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdEdit_price 
      Caption         =   "แก้ไขราคา"
      Height          =   375
      Left            =   6930
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1410
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8865
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4155
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5535
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   20
      Top             =   -90
      Width           =   11655
      Begin EMS.SmartTextBox txtF101Date 
         Height          =   315
         Left            =   9480
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   210
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   64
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
      Begin VB.CommandButton cmdF101 
         Caption         =   "..."
         Height          =   315
         Left            =   8130
         TabIndex        =   50
         Top             =   210
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   1
         Left            =   6810
         Style           =   1  'Graphical
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   555
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Enabled         =   0   'False
         Height          =   300
         Index           =   0
         Left            =   2550
         Style           =   1  'Graphical
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   555
         Width           =   375
      End
      Begin VB.CommandButton cmdF122No 
         Caption         =   "..."
         Height          =   315
         Left            =   3870
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   210
         Width           =   375
      End
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9720
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   6345
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   3660
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   6300
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
         Left            =   645
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2200
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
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
      Begin EMS.SmartTextBox txtF122No 
         Height          =   315
         Left            =   1530
         TabIndex        =   0
         Top             =   210
         Width           =   2295
         _ExtentX        =   4048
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
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   5790
         TabIndex        =   19
         Top             =   210
         Width           =   2295
         _ExtentX        =   4048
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1530
         TabIndex        =   1
         Top             =   555
         Width           =   975
         _ExtentX        =   1720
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
         Index           =   1
         Left            =   5790
         TabIndex        =   2
         Top             =   555
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1530
         TabIndex        =   4
         Top             =   885
         Width           =   9945
         _ExtentX        =   17542
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin MSMask.MaskEdBox mskBid_Time 
         Height          =   300
         Left            =   7935
         TabIndex        =   3
         Top             =   555
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   5
         Mask            =   "##.##"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้เสนอราคา"
         Height          =   4875
         Left            =   120
         TabIndex        =   29
         Top             =   1320
         Width           =   11475
         Begin EMS.ComboSelect cboVat 
            Height          =   315
            Left            =   1500
            TabIndex        =   53
            Top             =   3900
            Width           =   2800
            _ExtentX        =   4948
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
         Begin VB.CommandButton cmdSupplier 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Left            =   2340
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   3120
            Width           =   345
         End
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการเสนอราคา"
            Enabled         =   0   'False
            Height          =   435
            Left            =   9235
            TabIndex        =   9
            Top             =   4320
            Width           =   1995
         End
         Begin EMS.SmartTextBox txtSuppiler_address 
            Height          =   315
            Left            =   1500
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   3510
            Width           =   7515
            _ExtentX        =   13256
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
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Enabled         =   0   'False
            Height          =   375
            Left            =   10005
            TabIndex        =   8
            Top             =   3870
            Width           =   1230
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Enabled         =   0   'False
            Height          =   375
            Left            =   10005
            TabIndex        =   7
            Top             =   3450
            Width           =   1230
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Enabled         =   0   'False
            Height          =   375
            Left            =   10000
            TabIndex        =   6
            Top             =   3030
            Width           =   1230
         End
         Begin EMS.SmartTextBox txtSupplier_name 
            Height          =   315
            Left            =   2715
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   3120
            Width           =   6300
            _ExtentX        =   11113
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
         Begin EMS.SmartTextBox txtSupplier_no 
            Height          =   315
            Left            =   1500
            TabIndex        =   5
            Top             =   3120
            Width           =   825
            _ExtentX        =   1455
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
         Begin GridEX20.GridEX grdData 
            Height          =   2685
            Left            =   90
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   270
            Width           =   11235
            _ExtentX        =   19817
            _ExtentY        =   4736
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MultiSelect     =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSSB05.frx":0000
            FormatStyle(2)  =   "frmEMSSB05.frx":015C
            FormatStyle(3)  =   "frmEMSSB05.frx":020C
            FormatStyle(4)  =   "frmEMSSB05.frx":02C0
            FormatStyle(5)  =   "frmEMSSB05.frx":0398
            FormatStyle(6)  =   "frmEMSSB05.frx":0450
            FormatStyle(7)  =   "frmEMSSB05.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSSB05.frx":0550
         End
         Begin EMS.SmartTextBox txtVAT 
            Height          =   315
            Left            =   4335
            TabIndex        =   48
            Top             =   3900
            Width           =   360
            _ExtentX        =   635
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin VB.CommandButton cmdConfirmDetail 
            Caption         =   "บันทึกรายการ"
            Enabled         =   0   'False
            Height          =   375
            Left            =   10000
            TabIndex        =   44
            Top             =   3450
            Visible         =   0   'False
            Width           =   1230
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Enabled         =   0   'False
            Height          =   375
            Left            =   10000
            TabIndex        =   45
            Top             =   3870
            Visible         =   0   'False
            Width           =   1230
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "%"
            Height          =   195
            Left            =   4740
            TabIndex        =   46
            Top             =   3900
            Width           =   135
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทภาษี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   47
            Top             =   3900
            Width           =   885
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            Height          =   195
            Left            =   900
            TabIndex        =   36
            Top             =   3510
            Width           =   495
         End
         Begin VB.Label lblSupplierNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสผู้เสนอราคา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   0
            TabIndex        =   31
            Top             =   3120
            Width           =   1395
         End
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ - "
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   8670
         TabIndex        =   54
         Top             =   600
         Width           =   2700
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         Height          =   195
         Left            =   8910
         TabIndex        =   51
         Top             =   210
         Width           =   495
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   43
         Top             =   885
         Width           =   1335
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "อ้างอิง พ.1-01 เลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4350
         TabIndex        =   40
         Top             =   210
         Width           =   1365
      End
      Begin VB.Label lblF122No 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประกาศสอบราคาที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   120
         TabIndex        =   35
         Top             =   210
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   840
         TabIndex        =   34
         Top             =   555
         Width           =   615
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เปิดซองวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4860
         TabIndex        =   33
         Top             =   555
         Width           =   855
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เวลา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7515
         TabIndex        =   32
         Top             =   555
         Width           =   315
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Left            =   5550
         TabIndex        =   28
         Top             =   6360
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Left            =   8685
         TabIndex        =   27
         Top             =   6360
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2940
         TabIndex        =   26
         Top             =   6360
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   6360
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10290
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSB05"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB05"
Private Const FORM_TITLE = "บันทึกบัญชีเปรียบเทียบราคา (พ.1-22)"
Private Const SCREEN_ID = "EMSSB05"
Private mSCREEN_NO As String

Private Const LABEL_DOC_STATUS As String = "สถานะ - "

Private f122_service As clsF122_DAO
Private f122_data As clsF122_DTO
Private f122_data_d As clsF122_DTO

Private WithEvents frmDetail As frmEMSSB07
Attribute frmDetail.VB_VarHelpID = -1

Private FormMode As Enum_ScrMode
Private FormDetailMode As Enum_ScrMode

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mlstWarnFlag As Boolean
Private mWarnDocNO As String

Private WithEvents frmPrintPreview As frmPreview
Attribute frmPrintPreview.VB_VarHelpID = -1

Private last_f122_no As String

Private Enum GRID_DATA
   COL_SUPPLIER_ORDER_NO = 0
   COL_SUPPLIER_CODE
   COL_SUPPLIER_NAME
   COL_TOT_AMT_OFFER_GRID
   COL_TOT_AMT_NEGO_GRID
   COL_VAT_TYPE_GRID
   COL_VAT_RATE
   COL_FLAG_SELECT
   COL_F122_R_ID
   COL_SUPPLIER_ID
   COL_SUPPLIER_ADDR
   COL_VAT_TYPE
   COL_VAT_AMT
   COL_FLAG_ARREAR
   COL_TOT_AMT_OFFER
   COL_TOT_AMT_NEGO
   COL_TOT_AMT_OFFER_NOVAT
   COL_TOT_AMT_NEGO_NOVAT
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   F101
   SUPPLIER
   VAT
   Grid
End Enum

Public Property Let LstWarnFlag(val As Boolean)
   mlstWarnFlag = val
End Property

Public Property Let WarnDocNO(val As String)
   mWarnDocNO = val
End Property

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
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
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Call SetServiceCode
   
   Call InitForm_Style(Me, True, True, True)
   
   Set f122_service = New clsF122_DAO
   Set f122_data = New clsF122_DTO
   Set f122_data_d = New clsF122_DTO
   Set mCArray = New CgrdArray
   Set mCGridEX = New CGridEX
   
   Call initGrid
   Call LoadControl
   Call SetDocStatus
   
   FormMode = initial
   Call SetFormMode(FormMode)
   
   If mlstWarnFlag Then
      FormDetailMode = Ready
      FormMode = Add
      Call SetFormMode(FormMode)
      Call SetFormDetailMode(FormDetailMode)
      If Not GetF101(mWarnDocNO) Then GoTo BEFORE_EXIT
      Call SetUI(F101)
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เสนอราคา", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เสนอราคา", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเสนอ(รวม)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ต่อรองแล้ว(รวม)", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทภาษี", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "VAT", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "ร้านที่ตกลงซื้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
                                       
   m_TotalWidth = 17
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 320)
   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim tabIndex As Integer
   
   txtF122No.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdF122No.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtF101No.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdF101.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   For i = 0 To mskDate.count - 1
      mskDate.Item(i).tabIndex = tabIndex: tabIndex = tabIndex + 1
      cmdDate.Item(i).tabIndex = tabIndex: tabIndex = tabIndex + 1
   Next
   
   mskBid_Time.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtRemark.tabIndex = tabIndex: tabIndex = tabIndex + 1
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtSupplier_no.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSupplier.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cboVAT.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdAddDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdEditDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDeleteDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDetail.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdAdd.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdEdit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDelete.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSearch.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdPrint.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdEdit_price.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdSave.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtF122No.TabStop = True
   cmdF122No.TabStop = True
   txtF101No.TabStop = True
   cmdF101.TabStop = True
   
   For i = 0 To mskDate.count - 1
      mskDate.Item(i).TabStop = True
      cmdDate.Item(i).TabStop = True
   Next
   
   mskBid_Time.TabStop = True
   txtRemark.TabStop = True
   txtSupplier_no.TabStop = True
   cmdSupplier.TabStop = True
   cboVAT.TabStop = True
   
   cmdAddDetail.TabStop = True
   cmdEditDetail.TabStop = True
   cmdDeleteDetail.TabStop = True
   cmdDetail.TabStop = True
   
   cmdAdd.TabStop = True
   cmdEdit.TabStop = True
   cmdDelete.TabStop = True
   cmdSearch.TabStop = True
   cmdPrint.TabStop = True
   cmdSave.TabStop = True
   cmdExit.TabStop = True
   
   txtF122No.maxLength = 20
   txtF101No.maxLength = 20
   txtRemark.maxLength = 250
   txtSupplier_no.maxLength = 4
   txtVat.maxLength = 2
   
   For i = 0 To mskDate.count - 1
      mskDate.Item(i) = gConstMskDate
      cmdDate.Item(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   mskBid_Time = gConstMskTime
   
   Call cboVAT.AddItemData(gVatType.IncVatName, , gVatType.IncVat)
   Call cboVAT.AddItemData(gVatType.ExcVatName, , gVatType.ExcVat)
   Call cboVAT.AddItemData(gVatType.NoVatName, , gVatType.NoVat)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetServiceCode()
On Error GoTo ErrHandle

   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdSearch.tag = SERVICE_CODE_SEARCH
   cmdPrint.tag = SERVICE_CODE_PRINT
   cmdDetail.tag = "DETAIL"
   cmdEdit_price.tag = "EDIT_DETAIL"
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableServiceCode()
On Error GoTo ErrHandle
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   cmdAdd.Enabled = IIf(cmdAdd.Enabled, cBoolTag(cmdAdd.tag), False)
   cmdEdit.Enabled = IIf(cmdEdit.Enabled, cBoolTag(cmdEdit.tag), False)
   cmdDelete.Enabled = IIf(cmdDelete.Enabled, cBoolTag(cmdDelete.tag), False)
   cmdSearch.Enabled = IIf(cmdSearch.Enabled, cBoolTag(cmdSearch.tag), False)
   cmdPrint.Enabled = IIf(cmdPrint.Enabled, cBoolTag(cmdPrint.tag), False)
   cmdDetail.Enabled = IIf(cmdDetail.Enabled, cBoolTag(cmdDetail.tag), False)
   cmdEdit_price.Enabled = IIf(cmdEdit_price.Enabled, cBoolTag(cmdEdit_price.tag), False)
   
   cmdF122No.Enabled = IIf(cmdF122No.Enabled, cBoolTag(cmdSearch.tag), False)
   
   If Not mLock Is Nothing Then mLock.LockUI
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SetEnableServiceCode")
    Err.Raise gErrhandler.LastErrNo, "SetEnableServiceCode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDocStatus()
On Error GoTo ErrHandle
   
   Dim blnDocStatusOK As Boolean
   Dim blnNoStatus As Boolean
   Dim blnReady As Boolean
   
   If f122_data.GET_DOC_STATUS = "" Then
      blnNoStatus = True
   ElseIf f122_data.GET_DOC_STATUS = FLAG_Y Then
      blnDocStatusOK = True
   End If
   
   If FormMode = Ready Then blnReady = True

   cmdEdit.Enabled = Not blnDocStatusOK And blnReady
   cmdDelete.Enabled = Not blnDocStatusOK And blnReady
   
   lblStatus.Caption = IIf(Not blnNoStatus, LABEL_DOC_STATUS & f122_data.GET_DOC_STATUS_DESC, "")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDocStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDocStatus", gErrhandler.LastErrMsg
End Sub

Private Sub SetFlagQualify()
On Error GoTo ErrHandle
   
   Dim blnFlagQualifyOK As Boolean
   
   If f122_data.GET_FLAG_QUALIFY = FLAG_Y Then
      blnFlagQualifyOK = True
   End If
   
   txtF122No.Locked = blnFlagQualifyOK
   txtRemark.Locked = blnFlagQualifyOK
   mskDate(0).Enabled = Not blnFlagQualifyOK
   cmdDate(0).Enabled = Not blnFlagQualifyOK
   mskDate(1).Enabled = Not blnFlagQualifyOK
   cmdDate(1).Enabled = Not blnFlagQualifyOK
   mskBid_Time.Enabled = Not blnFlagQualifyOK
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFlagQualify")
   Err.Raise gErrhandler.LastErrNo, "SetFlagQualify", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailByStatus()
On Error GoTo ErrHandle

   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim blnIsNew As Boolean
   Dim blnArrear As Boolean
   Dim blnQualify As Boolean
   Dim blnHaveData As Boolean
   
   If mCArray.data(grdData.row, GRID_DATA.COL_F122_R_ID) = "" Then
      blnIsNew = True
   End If
   
   If mCArray.data(grdData.row, GRID_DATA.COL_FLAG_ARREAR) = FLAG_Y Then
      blnArrear = True
   End If
   
   If val(mCArray.data(grdData.row, GRID_DATA.COL_TOT_AMT_OFFER)) > 0 Or _
      val(mCArray.data(grdData.row, GRID_DATA.COL_TOT_AMT_NEGO)) > 0 Then
      blnHaveData = True
   End If
   
   If f122_data.GET_FLAG_QUALIFY = FLAG_Y Then
      blnQualify = True
   End If
   
   txtSupplier_no.Locked = Not blnArrear Or blnHaveData
   cmdSupplier.Enabled = blnArrear And Not blnHaveData
   cboVAT.Enabled = blnArrear And Not blnHaveData
   txtVat.Locked = (Not blnArrear Or blnHaveData) Or IIf(cboVAT.ValueStr = gVatType.NoVat, True, False)

   cmdEditDetail.Enabled = blnArrear And Not blnHaveData
   cmdDeleteDetail.Enabled = blnArrear And Not blnHaveData

   cmdDetail.Enabled = Not blnIsNew And cBoolTag(cmdDetail.tag)

   cmdAddDetail.Enabled = Not blnQualify
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailByStatus")
   Err.Raise gErrhandler.LastErrNo, "SetDetailByStatus", gErrhandler.LastErrMsg
End Sub

Private Sub ReArrangeOrderNo()
On Error GoTo ErrHandle

   Dim i As Integer
   
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, GRID_DATA.COL_SUPPLIER_ORDER_NO) = i
   Next
   
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReArrangeNo")
   Err.Raise gErrhandler.LastErrNo, "ReArrangeNo", gErrhandler.LastErrMsg
End Sub

Private Sub ReArrangeFlagSelect(ByVal selectFlag As Boolean, ByVal rowDes As Integer)
On Error GoTo ErrHandle

   Dim i As Integer
   Dim curRow As Integer
   
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, GRID_DATA.COL_FLAG_SELECT) = 0
   Next
   
   mCArray.data(rowDes, GRID_DATA.COL_FLAG_SELECT) = IIf(selectFlag, 1, 0)
   
   curRow = grdData.row
   mCGridEX.Rebind
   grdData.row = curRow
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RearrangeFlagSelect")
   Err.Raise gErrhandler.LastErrNo, "RearrangeFlagSelect", gErrhandler.LastErrMsg
End Sub

Private Sub ModifyGridData()
On Error GoTo ErrHandle
   
   Dim rowSelect As Integer
   
   Select Case FormDetailMode
      Case Enum_ScrMode.Add
         Dim pdata(GRID_DATA.COL_COUNT) As String
      
         pdata(GRID_DATA.COL_SUPPLIER_CODE) = txtSupplier_no.Text
         pdata(GRID_DATA.COL_SUPPLIER_NAME) = txtSupplier_Name.Text
         
         Select Case cboVAT.ValueStr
            Case gVatType.IncVat
               pdata(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
            
            Case gVatType.ExcVat
               pdata(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.ExcVatShortName
            
            Case gVatType.NoVat
               pdata(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.NoVatShortName
         End Select

         pdata(GRID_DATA.COL_VAT_RATE) = txtVat.Text
         pdata(GRID_DATA.COL_FLAG_SELECT) = 0
         pdata(GRID_DATA.COL_SUPPLIER_ID) = f122_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID
         pdata(GRID_DATA.COL_SUPPLIER_ADDR) = txtSuppiler_address.Text
         pdata(GRID_DATA.COL_VAT_TYPE) = cboVAT.ValueStr
         pdata(GRID_DATA.COL_FLAG_ARREAR) = FLAG_Y
         pdata(GRID_DATA.COL_VAT_AMT) = "0.00"
         pdata(GRID_DATA.COL_TOT_AMT_OFFER) = "0.00"
         pdata(GRID_DATA.COL_TOT_AMT_NEGO) = "0.00"
         pdata(GRID_DATA.COL_TOT_AMT_OFFER_NOVAT) = "0.00"
         pdata(GRID_DATA.COL_TOT_AMT_NEGO_NOVAT) = "0.00"
         
         If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         
         rowSelect = mCArray.ItemCount
         
      Case Else
         If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
      
         rowSelect = grdData.row
      
         If Not f122_data.GET_E6_SUPPLIER Is Nothing Then
            If f122_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID <> "" Then _
            mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_ID) = f122_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID
         End If
         
         mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_CODE) = txtSupplier_no.Text
         mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_NAME) = txtSupplier_Name.Text
         
         Select Case cboVAT.ValueStr
            Case gVatType.IncVat
               mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
            
            Case gVatType.ExcVat
               mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.ExcVatShortName
            
            Case gVatType.NoVat
               mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.NoVatShortName
         End Select

         mCArray(grdData.row, GRID_DATA.COL_VAT_RATE) = txtVat.Text
         mCArray(grdData.row, GRID_DATA.COL_SUPPLIER_ADDR) = txtSuppiler_address.Text
         mCArray(grdData.row, GRID_DATA.COL_VAT_TYPE) = cboVAT.ValueStr
   
   End Select

   Call ReArrangeOrderNo
   
   grdData.row = rowSelect

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ModifyGridData")
   Err.Raise gErrhandler.LastErrNo, "ModifyGridData", gErrhandler.LastErrMsg
End Sub

Private Sub AfterGetData()
On Error GoTo ErrHandle
   
   Call SetUI
   
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   
   FormMode = Ready
   Call SetFormMode(FormMode)
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "AfterGetData")
    Err.Raise gErrhandler.LastErrNo, "AfterGetData", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal typeUI As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   
   Select Case typeUI
      Case TYPE_UI.ALL
         Dim i As Integer
         Dim pdata() As String
         Dim tmpData() As String
         
         txtF122No.Text = f122_data.GET_F122_NO
         
         mskDate.Item(0) = ThaiDate(f122_data.GET_F122_DATE, , True)
         mskDate.Item(1) = ThaiDate(f122_data.GET_BID_DATE, , True)
         
         mskBid_Time = IIf(f122_data.GET_BID_TIME <> "", f122_data.GET_BID_TIME, gConstMskTime)
         txtRemark.Text = f122_data.GET_REMARK
         
         mCArray.Clear
         ReDim pdata(GRID_DATA.COL_COUNT) As String
         For i = 1 To f122_data.GET_F122_ARRAY_M.ItemCount
            If Not f122_data.GetRowDataDetail(0, tmpData, i) Then GoTo BEFORE_EXIT
            pdata(GRID_DATA.COL_SUPPLIER_ORDER_NO) = tmpData(GET_F122.COL_SUPPLIER_ORDER_NO)
            pdata(GRID_DATA.COL_SUPPLIER_CODE) = tmpData(GET_F122.COL_SUPPLIER_CODE)
            pdata(GRID_DATA.COL_SUPPLIER_NAME) = tmpData(GET_F122.COL_SUPPLIER_NAME)
            pdata(GRID_DATA.COL_TOT_AMT_OFFER_GRID) = Format_Number(tmpData(GET_F122.COL_TOT_AMT_OFFER))
            pdata(GRID_DATA.COL_TOT_AMT_NEGO_GRID) = Format_Number(tmpData(GET_F122.COL_TOT_AMT_NEGO))
            
            Select Case tmpData(GET_F122.COL_VAT_TYPE)
               Case gVatType.IncVat
                  pdata(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.IncVatShortName
               
               Case gVatType.ExcVat
                  pdata(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.ExcVatShortName
               
               Case gVatType.NoVat
                  pdata(GRID_DATA.COL_VAT_TYPE_GRID) = gVatType.NoVatShortName
            End Select
            
            pdata(GRID_DATA.COL_VAT_RATE) = tmpData(GET_F122.COL_VAT_RATE)
            pdata(GRID_DATA.COL_FLAG_SELECT) = IIf(tmpData(GET_F122.COL_FLAG_SELECT) = FLAG_Y, 1, 0)
            pdata(GRID_DATA.COL_F122_R_ID) = tmpData(GET_F122.COL_F122_R_ID)
            pdata(GRID_DATA.COL_SUPPLIER_ID) = tmpData(GET_F122.COL_SUPPLIER_ID)
            pdata(GRID_DATA.COL_SUPPLIER_ADDR) = tmpData(GET_F122.COL_SUPPLIER_ADDR)
            pdata(GRID_DATA.COL_VAT_TYPE) = tmpData(GET_F122.COL_VAT_TYPE)
            pdata(GRID_DATA.COL_VAT_AMT) = tmpData(GET_F122.COL_VAT_AMT)
            pdata(GRID_DATA.COL_FLAG_ARREAR) = tmpData(GET_F122.COL_FLAG_ARREAR)
            pdata(GRID_DATA.COL_TOT_AMT_OFFER) = tmpData(GET_F122.COL_TOT_AMT_OFFER)
            pdata(GRID_DATA.COL_TOT_AMT_NEGO) = tmpData(GET_F122.COL_TOT_AMT_NEGO)
            pdata(GRID_DATA.COL_TOT_AMT_OFFER_NOVAT) = tmpData(GET_F122.COL_TOT_AMT_OFFER_NOVAT)
            pdata(GRID_DATA.COL_TOT_AMT_NEGO_NOVAT) = tmpData(GET_F122.COL_TOT_AMT_NEGO_NOVAT)
         
            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next
         
         mCGridEX.Rebind
         
         txtCreateUser.Text = f122_data.GET_CREATE_USER
         txtCreateDate.Text = ThaiDate(f122_data.GET_CREATE_DATETIME, , True)
         txtUpdateUser.Text = f122_data.GET_UPDATE_USER
         txtUpdateDate.Text = ThaiDate(f122_data.GET_UPDATE_DATETIME, , True)
         
         Call SetUI(F101)
         Call SetUI(Grid)
         
      Case TYPE_UI.F101
         txtF101No.Text = f122_data.GET_F101_NO
         txtF101Date.Text = ThaiDate(f122_data.GET_F101_DATE, , True)
         
      Case TYPE_UI.SUPPLIER
         txtSupplier_no.Text = f122_data.GET_E6_SUPPLIER.GET_SUPPLIER_CODE
         txtSupplier_Name.Text = f122_data.GET_E6_SUPPLIER.GET_SUPPLIER_NAME
         txtSuppiler_address.Text = f122_data.GET_E6_SUPPLIER.GET_ADDRESS
         
      Case TYPE_UI.VAT
         txtVat.Text = f122_data.GET_E6_VAT.GET_VAT_RATE
      
      Case TYPE_UI.Grid
         If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
         
         txtSupplier_no.Text = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_CODE)
         txtSupplier_Name.Text = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_NAME)
         txtSuppiler_address.Text = mCArray.data(grdData.row, GRID_DATA.COL_SUPPLIER_ADDR)
         
         txtVat.Text = mCArray.data(grdData.row, GRID_DATA.COL_VAT_RATE)
         Select Case mCArray.data(grdData.row, GRID_DATA.COL_VAT_TYPE)
            Case gVatType.IncVat
               cboVAT.Text = gVatType.IncVatName
            Case gVatType.ExcVat
               cboVAT.Text = gVatType.ExcVatName
            Case gVatType.NoVat
               cboVAT.Text = gVatType.NoVatName
               txtVat.Text = ""
         End Select
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim isQualify As Boolean
   Dim pdata(GRID_DATA.COL_COUNT) As String
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, GRID_DATA.COL_FLAG_SELECT) <> 0 Then
         isQualify = True
      End If
      
      pdata(GRID_DATA.COL_F122_R_ID) = pdata(GRID_DATA.COL_F122_R_ID) & _
      mCArray.data(i, GRID_DATA.COL_F122_R_ID) & "|"
      
      pdata(GRID_DATA.COL_SUPPLIER_ORDER_NO) = pdata(GRID_DATA.COL_SUPPLIER_ORDER_NO) & _
      mCArray.data(i, GRID_DATA.COL_SUPPLIER_ORDER_NO) & "|"
      
      pdata(GRID_DATA.COL_SUPPLIER_ID) = pdata(GRID_DATA.COL_SUPPLIER_ID) & _
      mCArray.data(i, GRID_DATA.COL_SUPPLIER_ID) & "|"
      
      pdata(GRID_DATA.COL_FLAG_SELECT) = pdata(GRID_DATA.COL_FLAG_SELECT) & _
      IIf(CBool(mCArray.data(i, GRID_DATA.COL_FLAG_SELECT)), FLAG_Y, FLAG_N) & "|"
      
      pdata(GRID_DATA.COL_FLAG_ARREAR) = pdata(GRID_DATA.COL_FLAG_ARREAR) & _
      mCArray.data(i, GRID_DATA.COL_FLAG_ARREAR) & "|"
      
      pdata(GRID_DATA.COL_VAT_TYPE) = pdata(GRID_DATA.COL_VAT_TYPE) & _
      mCArray.data(i, GRID_DATA.COL_VAT_TYPE) & "|"
      
      pdata(GRID_DATA.COL_VAT_RATE) = pdata(GRID_DATA.COL_VAT_RATE) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_VAT_RATE), 0) & "|"
      
      pdata(GRID_DATA.COL_VAT_AMT) = pdata(GRID_DATA.COL_VAT_AMT) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_VAT_AMT)) & "|"
      
      pdata(GRID_DATA.COL_TOT_AMT_OFFER) = pdata(GRID_DATA.COL_TOT_AMT_OFFER) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_AMT_OFFER)) & "|"
      
      pdata(GRID_DATA.COL_TOT_AMT_OFFER_NOVAT) = pdata(GRID_DATA.COL_TOT_AMT_OFFER_NOVAT) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_AMT_OFFER_NOVAT)) & "|"
      
      pdata(GRID_DATA.COL_TOT_AMT_NEGO) = pdata(GRID_DATA.COL_TOT_AMT_NEGO) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_AMT_NEGO)) & "|"
      
      pdata(GRID_DATA.COL_TOT_AMT_NEGO_NOVAT) = pdata(GRID_DATA.COL_TOT_AMT_NEGO_NOVAT) & _
      UnFormat_Number(mCArray.data(i, GRID_DATA.COL_TOT_AMT_NEGO_NOVAT)) & "|"
      
   Next
   
   f122_data.SET_F122_NO = txtF122No.Text
   f122_data.SET_F122_DATE = DateDMY2YMD(mskDate.Item(0))
   f122_data.SET_BID_DATE = DateDMY2YMD(mskDate.Item(1))
   f122_data.SET_BID_TIME = IIf(mskBid_Time <> gConstMskTime, mskBid_Time, "")
   f122_data.SET_REMARK = txtRemark.Text
   f122_data.SET_FLAG_QUALIFY = IIf(isQualify, FLAG_Y, FLAG_N)
   
   f122_data.SET_R_REC_COUNT = mCArray.ItemCount
   
   f122_data.SET_F122_R_ID = pdata(GRID_DATA.COL_F122_R_ID)
   f122_data.SET_SUPPLIER_ORDER_NO = pdata(GRID_DATA.COL_SUPPLIER_ORDER_NO)
   f122_data.SET_SUPPLIER_ID = pdata(GRID_DATA.COL_SUPPLIER_ID)
   f122_data.SET_FLAG_SELECT = pdata(GRID_DATA.COL_FLAG_SELECT)
   f122_data.SET_FLAG_ARREAR = pdata(GRID_DATA.COL_FLAG_ARREAR)
   f122_data.SET_VAT_TYPE = pdata(GRID_DATA.COL_VAT_TYPE)
   f122_data.SET_VAT_RATE = pdata(GRID_DATA.COL_VAT_RATE)
   f122_data.SET_VAT_AMT = pdata(GRID_DATA.COL_VAT_AMT)
   f122_data.SET_TOT_AMT_OFFER = pdata(GRID_DATA.COL_TOT_AMT_OFFER)
   f122_data.SET_TOT_AMT_OFFER_NOVAT = pdata(GRID_DATA.COL_TOT_AMT_OFFER_NOVAT)
   f122_data.SET_TOT_AMT_NEGO = pdata(GRID_DATA.COL_TOT_AMT_NEGO)
   f122_data.SET_TOT_AMT_NEGO_NOVAT = pdata(GRID_DATA.COL_TOT_AMT_NEGO_NOVAT)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal typeUI As TYPE_UI = TYPE_UI.ALL, Optional ByVal notClearF122No As Boolean = False)
On Error GoTo ErrHandle

   Dim i As Integer
   
   Select Case typeUI
      Case TYPE_UI.Grid
         txtSupplier_no.Text = ""
         txtSupplier_Name.Text = ""
         txtSuppiler_address.Text = ""
   
         cboVAT.TextClear
         txtVat.Text = ""
         
      Case Else
         f122_data.SET_F122_ID = ""
         f122_data.SET_F101_ID = ""
         f122_data.SET_DOC_STATUS = ""
         
         If Not notClearF122No Then txtF122No.Text = ""
         
         txtF101No.Text = ""
         txtF101Date.Text = ""
         
         For i = 0 To mskDate.count - 1
            mskDate.Item(i) = gConstMskDate
         Next
         
         mskBid_Time = gConstMskTime
         txtRemark.Text = ""
         
         txtCreateUser.Text = ""
         txtCreateDate.Text = ""
         txtUpdateUser.Text = ""
         txtUpdateDate.Text = ""
         
         mCArray.Clear
         mCGridEX.Rebind
         
         Call ClearUI(Grid)
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim blnInit As Boolean
   Dim blnAdd As Boolean
   Dim blnEdit As Boolean
   Dim blnReady As Boolean
   Dim blnHaveData As Boolean
   Dim blnFlagQualifyOK As Boolean
   
   Select Case Mode
      Case Enum_ScrMode.initial
         blnInit = True
      
      Case Enum_ScrMode.Add
         blnAdd = True
      
      Case Enum_ScrMode.edit
         blnEdit = True
      
      Case Enum_ScrMode.Ready
         blnReady = True
   End Select

   If mCArray.ItemCount > 0 Then blnHaveData = True
   
   If f122_data.GET_FLAG_QUALIFY = FLAG_Y Then
      blnFlagQualifyOK = True
   End If
   
   txtF122No.Locked = False
   cmdF122No.Enabled = blnInit Or blnReady
   txtF101No.Locked = Not blnAdd
   cmdF101.Enabled = blnAdd
   
   For i = 0 To mskDate.count - 1
      mskDate.Item(i).Enabled = blnAdd Or blnEdit
      cmdDate.Item(i).Enabled = blnAdd Or blnEdit
   Next
   
   mskBid_Time.Enabled = blnAdd Or blnEdit
   txtRemark.Locked = blnInit Or blnReady
   
   txtSupplier_no.Locked = True
   cmdSupplier.Enabled = False
   cboVAT.Enabled = False
   txtVat.Locked = True
   
   cmdDetail.Enabled = Not blnInit And blnHaveData
   grdData.Enabled = Not blnInit And blnHaveData
   
   cmdAddDetail.Enabled = False
   cmdEditDetail.Enabled = False
   cmdDeleteDetail.Enabled = False
   cmdConfirmDetail.Enabled = False
   cmdCancelDetail.Enabled = False
   
   cmdAdd.Enabled = blnInit Or blnReady
   cmdEdit.Enabled = blnReady
   cmdDelete.Enabled = blnReady
   cmdSearch.Enabled = blnInit Or blnReady
   cmdPrint.Enabled = blnReady
   cmdEdit_price.Enabled = blnReady And blnHaveData And Not blnFlagQualifyOK
   cmdSave.Enabled = blnAdd Or blnEdit
   cmdCancel.Enabled = blnAdd Or blnEdit
   cmdExit.Enabled = blnInit Or blnReady
   
   cmdAdd.Visible = Not blnEdit
   cmdEdit.Visible = blnEdit Or blnReady
   cmdDelete.Visible = blnReady
   cmdSearch.Visible = blnInit Or blnReady
   cmdPrint.Visible = blnReady
   cmdEdit_price.Visible = blnReady And blnHaveData
   cmdSave.Visible = blnAdd Or blnEdit
   cmdCancel.Visible = blnAdd Or blnEdit
   cmdExit.Visible = blnInit Or blnReady
   
   Call SetDocStatus
   Call SetEnableServiceCode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormDetailMode(ByVal Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Dim blnAddMode As Boolean
   Dim blnHaveData As Boolean
   
   If Mode = Add Then blnAddMode = True
   If mCArray.ItemCount > 0 Then blnHaveData = True
   
   cmdAddDetail.Enabled = Not blnAddMode
   cmdEditDetail.Enabled = Not blnAddMode And blnHaveData
   cmdDeleteDetail.Enabled = Not blnAddMode And blnHaveData
   cmdConfirmDetail.Enabled = blnAddMode
   cmdCancelDetail.Enabled = blnAddMode
   
   cmdDetail.Enabled = Not blnAddMode And blnHaveData
   
   cmdEditDetail.Visible = Not blnAddMode
   cmdDeleteDetail.Visible = Not blnAddMode
   cmdConfirmDetail.Visible = blnAddMode
   cmdCancelDetail.Visible = blnAddMode
   
   txtSupplier_no.Locked = Not blnAddMode And Not blnHaveData
   cmdSupplier.Enabled = blnAddMode Or blnHaveData
   cboVAT.Enabled = blnAddMode Or blnHaveData
   
   If blnAddMode Then
      txtVat.Locked = IIf(cboVAT.Text = "", True, False)
   Else
      txtVat.Locked = Not blnHaveData
   End If
   
   grdData.Enabled = Not blnAddMode And blnHaveData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFormDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetFormDetailMode", gErrhandler.LastErrMsg
End Sub

Private Function LstF122() As Boolean
On Error GoTo ErrHandle
   
   LstF122 = False
   
   Dim frmSrh As frmEMSSB06
   Set frmSrh = New frmEMSSB06
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f122_data.SET_F122_NO = frmSrh.GET_F122_NO
   
   LstF122 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF122")
   Err.Raise gErrhandler.LastErrNo, "LstF122", gErrhandler.LastErrMsg
End Function

Private Function LstF122D(Optional ByVal fromEdit As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   LstF122D = False
   
   f122_data_d.SET_F122_R_ID = mCArray.data(grdData.row, GRID_DATA.COL_F122_R_ID)
   f122_data_d.SET_F122_ID = f122_data.GET_F122_ID
   
   If Not f122_service.LstF122D(f122_data_d) Then GoTo BEFORE_EXIT
   
   Set frmDetail = New frmEMSSB07
   
   frmDetail.SET_BLN_EDIT_PRICE = fromEdit
   frmDetail.SET_F122_DATA = f122_data_d
   frmDetail.SET_F122_R_ROW = grdData.row
   frmDetail.SET_PARENT_FORM = Me
   
   Call Openform_Child(frmDetail, , True)
   
   LstF122D = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF122D")
   Err.Raise gErrhandler.LastErrNo, "LstF122D", gErrhandler.LastErrMsg
End Function

Private Function LstF101() As Boolean
On Error GoTo ErrHandle
   
   LstF101 = False
   
   Dim frmSrh As frmEMSSB04
   Set frmSrh = New frmEMSSB04
   
   Call Load(frmSrh)
   frmSrh.SET_BLN_F122 = True
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.GET_CONFIRM Then GoTo BEFORE_EXIT
   f122_data.SET_F101_ID = frmSrh.GET_F101_ID
   f122_data.SET_F101_NO = frmSrh.GET_F101_NO
   f122_data.SET_F101_DATE = frmSrh.GET_F101_DATE
   
   LstF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstF101")
   Err.Raise gErrhandler.LastErrNo, "LstF101", gErrhandler.LastErrMsg
End Function

Private Function GetVat() As Boolean
On Error GoTo ErrHandle

   GetVat = False
   
   Dim vatDate As String
   vatDate = DateDMY2YMD(mskDate(0))
   
   If Not f122_service.GetVat(vatDate, f122_data) Then GoTo BEFORE_EXIT
   
   GetVat = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetVat")
   Err.Raise gErrhandler.LastErrNo, "GetVat", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle
    
    SaveData = False
        
        Select Case FormMode
            
            Case Enum_ScrMode.Add
                If Not f122_service.InsF122(f122_data) Then GoTo BEFORE_EXIT
            
            Case Enum_ScrMode.edit
                If Not f122_service.UpdF122(f122_data) Then GoTo BEFORE_EXIT
        
        End Select

    SaveData = True
    
BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "SaveData")
    Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DelF122() As Boolean
On Error GoTo ErrHandle
    
   DelF122 = False
    
   If Not f122_service.DelF122(f122_data) Then GoTo BEFORE_EXIT

   DelF122 = True
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetF122() As Boolean
On Error GoTo ErrHandle
   
   GetF122 = False
   
   If Not f122_service.GetF122(f122_data) Then GoTo BEFORE_EXIT
   
   last_f122_no = f122_data.GET_F122_NO
   
   GetF122 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF122")
   Err.Raise gErrhandler.LastErrNo, "GetF122", gErrhandler.LastErrMsg
End Function

Private Function GetF101(ByVal f101_no As String) As Boolean
On Error GoTo ErrHandle
   
   GetF101 = False
   
   If Not f122_service.GetF101(f101_no, f122_data) Then GoTo BEFORE_EXIT
   
   GetF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF101")
   Err.Raise gErrhandler.LastErrNo, "GetF101", gErrhandler.LastErrMsg
End Function

Private Function LstSupplier() As Boolean
On Error GoTo ErrHandle
   
   LstSupplier = False
   
   Dim frmSrh As frmACCL005
   Set frmSrh = New frmACCL005
   
   Call Load(frmSrh)
   Call frmSrh.Show(vbModal)
   
   If Not frmSrh.P_SELECTED Then GoTo BEFORE_EXIT
   txtSupplier_no.Text = frmSrh.P_SUPPLIER_CODE
   
   LstSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstSupplier")
   Err.Raise gErrhandler.LastErrNo, "LstSupplier", gErrhandler.LastErrMsg
End Function

Private Function GetSupplier(ByVal supplier_no As String) As Boolean
On Error GoTo ErrHandle
   
   GetSupplier = False
   
   If Not f122_service.GetSupplier(supplier_no, f122_data) Then GoTo BEFORE_EXIT
   
   GetSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Private Function ValidateForm() As Boolean
On Error GoTo ErrHandle
   
   ValidateForm = False
   
   Dim i As Integer
   
   If Not AccValidate_Lengh(txtF122No.Text, lblF122No.Caption, 1, 50, True, True) Then
      mLock.UnlockUI
      If txtF122No.Enabled And txtF122No.Visible Then
         txtF122No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If f122_data.GET_F101_ID = "" Then
      Call MsgBox(GetMsg(Missing_Data, "อ้างอิง พ.1-01 เลขที่") _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Item(0).Text, Label2.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate.Item(0).Enabled And mskDate.Item(0).Visible Then
         mskDate.Item(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Item(1).Text, Label3.Caption, True, True) Then
      mLock.UnlockUI
      If mskDate.Item(1).Enabled And mskDate.Item(1).Visible Then
         mskDate.Item(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Date_Compare(mskDate(1).Text, mskDate(0).Text, "วันที่เปิดซอง", "วันที่ประกาศสอบราคา", DATECMP_LESSER) Then
      mLock.UnlockUI
      With mskDate(1)
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   For i = mskDate.LBound To mskDate.UBound
      If Not mskDate(i) Is Nothing Then
         If Not AccValidate_Date_Compare(mskDate(i).Text, txtF101Date.Text, IIf(i = 0, Label2.Caption, Label3.Caption), "วันที่อ้างอิง พ.1-01", DATECMP_LESSER) Then
            mLock.UnlockUI
            With mskDate(i)
              If .Visible And .Enabled Then .SetFocus
            End With
            GoTo BEFORE_EXIT
         End If
      End If
   Next
   
   If Not ValidateBidTime Then GoTo BEFORE_EXIT
   
   If mCArray.ItemCount = 0 Then
      Call MsgBox("กรุณากรอกข้อมูลผู้เสนอราคา", vbExclamation, "ข้อควรระวัง")
      mLock.UnlockUI
      If cmdAddDetail.Enabled And cmdAddDetail.Visible Then
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   ValidateForm = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateForm")
   Err.Raise gErrhandler.LastErrNo, "ValidateForm", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
   
   ValidateDetail = False
   
   Dim i As Integer
   Dim supplierID As String
   
   If Not f122_data.GET_E6_SUPPLIER Is Nothing Then
      supplierID = f122_data.GET_E6_SUPPLIER.GET_SUPPLIER_ID
   End If
   
   Select Case FormDetailMode
      Case Enum_ScrMode.Add
         If supplierID = "" Then
            Call MsgBox(GetMsg(Missing_Data, "รหัสผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSupplier_no.SetFocus
            GoTo BEFORE_EXIT
         End If
      
      Case Else
         If txtSupplier_Name.Text = "" Or txtSuppiler_address.Text = "" Then
            Call MsgBox(GetMsg(Missing_Data, "รหัสผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSupplier_no.SetFocus
            GoTo BEFORE_EXIT
         End If
   End Select
   
   If supplierID <> "" Then
      For i = 1 To mCArray.ItemCount
         If FormDetailMode <> Ready Or i <> grdData.row Then
            If supplierID = mCArray.data(i, GRID_DATA.COL_SUPPLIER_ID) Then
               Call MsgBox(GetMsg(Duplicate_Data, "รหัสผู้เสนอราคา"), vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
         End If
      Next
   End If
   
   If cboVAT.ValueStr = "" Then
      Call MsgBox(GetMsg(Missing_Data, "ประเภทภาษี"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboVAT.Enabled And cboVAT.Visible Then
         cboVAT.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboVAT.ValueStr
      Case gVatType.IncVat, gVatType.ExcVat
         If Not AccValidate_Number(txtVat.Text, "อัตราภาษี", True, True) Then
            mLock.UnlockUI
            If txtVat.Enabled And txtVat.Visible Then
               txtVat.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End Select

   ValidateDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ValidateBidTime() As Boolean
On Error GoTo ErrHandle

   ValidateBidTime = False
   
   Dim isInValid As Boolean
   Dim msgError As String
   Dim msgEx As String
   Dim timeHourData As String
   Dim timeMinData As String
   
   If mskBid_Time <> gConstMskTime Then
      timeHourData = Left$(mskBid_Time.Text, 2)
      timeMinData = Right$(mskBid_Time.Text, 2)
      
      If Not IsNumeric(timeHourData) Then
         isInValid = True
         msgError = " รูปแบบชั่วโมง "
         GoTo BEFORE_EXIT
      End If
      
      If CInt(timeHourData) > 23 Then
         isInValid = True
         msgError = " รูปแบบชั่วโมง "
         msgEx = " จำนวนชั่วโมงต้องไม่มากกว่า 23 ชั่วโมง "
         GoTo BEFORE_EXIT
      Else
         
'      If CInt(timeHourData) = 24 Then
'         mskBid_Time.Text = "00." & Right$(mskBid_Time.Text, 2)
'      End If
      
      End If
      
      If Not IsNumeric(timeMinData) Then
         isInValid = True
         msgError = " รูปแบบนาที "
         GoTo BEFORE_EXIT
      End If
      
      If CInt(timeMinData) > 59 Then
         isInValid = True
         msgError = " รูปแบบนาที "
         msgEx = " จำนวนนาทีต้องไม่มากกว่า 59 นาที "
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateBidTime = True

BEFORE_EXIT:
   
   If isInValid Then
      Call MsgBox(GetMsg(Invalid_Data, Label4.Caption & _
                         msgError, msgEx) _
                        , vbExclamation _
                        , MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskBid_Time.Enabled And mskBid_Time.Visible Then
         mskBid_Time.SetFocus
      End If
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBidTime")
   Err.Raise gErrhandler.LastErrNo, "ValidateBidTime", gErrhandler.LastErrMsg
End Function

Private Sub CalculateVat(ByVal rowSelect As String)
On Error GoTo ErrHandle
   
   Dim vatRate As Integer
   Dim vatAmt As Double
   
   Dim vatAmtOffer As Double
   Dim vatAmtnego As Double
   
   Dim totOffer As Double
   Dim totNego As Double
   
   Dim totOfferNoVat As Double
   Dim totNegoNoVat As Double
   
   vatRate = val(mCArray.data(rowSelect, GRID_DATA.COL_VAT_RATE))
   totOffer = val(mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_OFFER))
   totNego = val(mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_NEGO))
   
   totOfferNoVat = totOffer
   totNegoNoVat = totNego
   
   Select Case mCArray.data(rowSelect, GRID_DATA.COL_VAT_TYPE)
      Case gVatType.IncVat
         vatAmtOffer = Round(totOffer * (vatRate / (100 + vatRate)), 2)
         vatAmtnego = Round(totNego * (vatRate / (100 + vatRate)), 2)
         
         totOfferNoVat = totOffer - vatAmtOffer
         totNegoNoVat = totNego - vatAmtnego
         
         vatAmt = vatAmtnego
         
      Case gVatType.ExcVat
         vatAmtOffer = Round(totOffer * (vatRate / 100), 2)
         vatAmtnego = Round(totNego * (vatRate / 100), 2)
         
         vatAmt = vatAmtnego
      
      Case gVatType.NoVat
         vatAmt = 0
   End Select
   
   mCArray.data(rowSelect, GRID_DATA.COL_VAT_AMT) = vatAmt
   mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_OFFER_NOVAT) = totOfferNoVat
   mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_NEGO_NOVAT) = totNegoNoVat
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateVat")
   Err.Raise gErrhandler.LastErrNo, "CalculateVat", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   Call SetHighLightMaskEdBox(mskDate(Index))
   mLock.UnlockUI
   mskDate.Item(Index).SetFocus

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

Private Sub cmdEdit_Price_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstF122D(True) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Price_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstF122D Then GoTo BEFORE_EXIT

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

Private Sub cmdF101_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LstF101 Then GoTo BEFORE_EXIT
   Call SetUI(F101)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF101_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmDetail_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim rowSelect As Integer
   
   If FormMode <> Ready Then GoTo BEFORE_EXIT
   
   If frmDetail.GET_BLN_EDIT_PRICE Then
      rowSelect = frmDetail.GET_F122_R_ROW
      If frmDetail.GET_NO_ARREAR Then
         mCArray.data(rowSelect, GRID_DATA.COL_FLAG_ARREAR) = FLAG_N
      Else
         mCArray.data(rowSelect, GRID_DATA.COL_FLAG_ARREAR) = FLAG_Y
      End If
      
      If frmDetail.GET_SAVE Then
         mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_OFFER_GRID) = _
         Format_Number(frmDetail.GET_F122_DATA.GET_TOT_AMT_OFFER)
         mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_NEGO_GRID) = _
         Format_Number(frmDetail.GET_F122_DATA.GET_TOT_AMT_NEGO)
         
         mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_OFFER) = _
         UnFormat_Number(frmDetail.GET_F122_DATA.GET_TOT_AMT_OFFER)
         mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_NEGO) = _
         UnFormat_Number(frmDetail.GET_F122_DATA.GET_TOT_AMT_NEGO)
   
         mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_OFFER_NOVAT) = _
         UnFormat_Number(frmDetail.GET_F122_DATA.GET_TOT_AMT_OFFER)
         mCArray.data(rowSelect, GRID_DATA.COL_TOT_AMT_NEGO_NOVAT) = _
         UnFormat_Number(frmDetail.GET_F122_DATA.GET_TOT_AMT_NEGO)
         
         Call CalculateVat(rowSelect)
      End If
      
      mCGridEX.Rebind
      grdData.row = rowSelect
      
      Call SetDetailByStatus
      
      FormMode = Ready
      Call SetFormMode(FormMode)
   End If
   
   Set frmDetail = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmDetail_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmPrintPreview_UnloadForm()
On Error GoTo ErrHandle

   If Not frmPrintPreview Is Nothing Then Set frmPrintPreview = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "frmPrintPreview_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If FormMode <> edit Then GoTo BEFORE_EXIT
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   If grdData.COL - 1 <> GRID_DATA.COL_FLAG_SELECT Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim msg As String
   Dim selectFlag As Boolean
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, GRID_DATA.COL_FLAG_ARREAR) = FLAG_Y Then GoTo BEFORE_EXIT
   Next
   
   selectFlag = CBool(mCArray.data(grdData.row, GRID_DATA.COL_FLAG_SELECT))
   
   If Not selectFlag Then
      msg = "ต้องการเลือก " & txtSupplier_Name.Text & " หรือไม่"
   Else
      msg = "ต้องการยกเลิกการเลือก " & txtSupplier_Name.Text & " ใช่หรือไม่"
   End If
   
   If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   f122_data.SET_FLAG_QUALIFY = IIf(Not selectFlag, FLAG_Y, FLAG_N)
   
   Call ReArrangeFlagSelect(Not selectFlag, grdData.row)
   Call SetDetailByStatus
   Call SetFlagQualify

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim blnLockVat As Boolean
   
   Call SetUI(Grid)
   
   If (FormMode = initial) Or (FormMode = Ready) Then blnLockVat = True
   txtVat.Locked = blnLockVat Or IIf(cboVAT.ValueStr = gVatType.NoVat, True, False)
   
   If FormMode = edit Then Call SetDetailByStatus
   
   If f122_data.GET_E6_SUPPLIER Is Nothing Then GoTo BEFORE_EXIT
   f122_data.GET_E6_SUPPLIER.SET_SUPPLIER_ID = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF122No_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstF122 Then GoTo BEFORE_EXIT
   If Not GetF122() Then GoTo BEFORE_EXIT
   Call AfterGetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF122No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF122No_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   If f122_data.GET_F122_ID = "" Then GoTo BEFORE_EXIT
   Call ClearUI(ALL, True)
   FormMode = initial
   Call SetFormMode(FormMode)
   Call SetDocStatus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF122No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF122No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If FormMode <> initial And FormMode <> Ready Then GoTo BEFORE_EXIT
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      mLock.UnlockUI
      If txtF122No.Enabled And txtF122No.Visible Then
         txtF122No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF122No.Text, lblF122No.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF122No.Enabled And txtF122No.Visible Then
         txtF122No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   f122_data.SET_F122_NO = txtF122No.Text
   If Not GetF122() Then GoTo BEFORE_EXIT
   Call AfterGetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF122No_KeyPress")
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
   
   If txtF101Date.Text <> "" Then txtF101Date.Text = ""
   f122_data.SET_F101_ID = ""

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
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtF101No.Text, lblF101.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF101No.Enabled And txtF101No.Visible Then
         txtF101No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetF101(txtF101No.Text) Then GoTo BEFORE_EXIT
   Call SetUI(F101)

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

Private Sub txtSupplier_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtSupplier_Name.Text <> "" Then txtSupplier_Name.Text = ""
   If txtSuppiler_address.Text <> "" Then txtSuppiler_address.Text = ""
   If f122_data.GET_E6_SUPPLIER Is Nothing Then GoTo BEFORE_EXIT
   f122_data.GET_E6_SUPPLIER.SET_SUPPLIER_ID = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplier_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplier_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtSupplier_no.Text, lblSupplierNo.Caption, 1, 4, True, False) Then
      mLock.UnlockUI
      If txtSupplier_no.Enabled And txtSupplier_no.Visible Then
         txtSupplier_no.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetSupplier(txtSupplier_no.Text) Then GoTo BEFORE_EXIT
   Call SetUI(SUPPLIER)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplier_no_KeyPress")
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

   If Not LstF122() Then GoTo BEFORE_EXIT
   If Not GetF122() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cboVAT_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case cboVAT.ValueStr
      Case gVatType.IncVat, gVatType.ExcVat
         If txtVat.Text <> "" Then
            If CInt(txtVat.Text) = 0 Then
               If Not GetVat Then GoTo BEFORE_EXIT
               Call SetUI(VAT)
            End If
         Else
            If Not GetVat Then GoTo BEFORE_EXIT
            Call SetUI(VAT)
         End If
         txtVat.Locked = False
         
      Case gVatType.NoVat
         txtVat.Text = ""
         txtVat.Locked = True
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboVat_Click")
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
   
   Call ClearUI
   
   FormMode = Add
   Call SetFormMode(FormMode)
   
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   
   mLock.UnlockUI
   If txtF122No.Visible And txtF122No.Enabled Then
      txtF122No.SetFocus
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

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearUI(Grid)
   cboVAT.listindex = 0
   If Not GetVat Then GoTo BEFORE_EXIT
   Call SetUI(VAT)
   FormDetailMode = Add
   Call SetFormDetailMode(FormDetailMode)
   mLock.UnlockUI
   If txtSupplier_no.Enabled And txtSupplier_no.Visible Then
      txtSupplier_no.SetFocus
   End If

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
   
   Call ClearUI
   
   If FormMode <> edit Then
      FormMode = initial
      Call SetFormMode(FormMode)
      GoTo BEFORE_EXIT
   End If
   
   f122_data.SET_F122_NO = last_f122_no
   
   If Not GetF122() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearUI(Grid)
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   
   Call SetUI(Grid)
   Call SetDetailByStatus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirmDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   Call ModifyGridData
   Call ClearUI(Grid)
   
   cboVAT.listindex = 0
   txtVat.Locked = False
   
   If Not GetVat Then GoTo BEFORE_EXIT
   Call SetUI(VAT)
   
   f122_data.GET_E6_SUPPLIER.SET_SUPPLIER_ID = ""
   
   mLock.UnlockUI
   If txtSupplier_no.Enabled And txtSupplier_no.Visible Then
      txtSupplier_no.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirmDetail_Click")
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
   
   FormMode = edit
   Call SetFormMode(FormMode)
   
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   Call SetDetailByStatus
   Call SetFlagQualify
   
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
   
   Dim currRow As Integer
   
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   
   currRow = grdData.row
   
   Call ModifyGridData
   
   grdData.row = currRow
   
   Call SetUI(Grid)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirmDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LstSupplier Then GoTo BEFORE_EXIT
   If Not GetSupplier(txtSupplier_no.Text) Then GoTo BEFORE_EXIT
   Call SetUI(SUPPLIER)
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Call GetUI
   
   If Not SaveData Then GoTo BEFORE_EXIT
   If Not GetF122() Then GoTo BEFORE_EXIT
   Call AfterGetData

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm) _
            , vbYesNo + vbQuestion + vbDefaultButton2 _
            , MSG_TITLE_QUESTION) _
            = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DelF122() Then GoTo BEFORE_EXIT
   Call ClearUI
   
   FormDetailMode = initial
   Call SetFormDetailMode(FormDetailMode)
   
   FormMode = initial
   Call SetFormMode(FormMode)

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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.row = 0 And mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Dim rowSelect As Integer
   
   rowSelect = grdData.row
   
   Call ClearUI(Grid)
   Call mCArray.Remove(grdData.row)
   Call ReArrangeOrderNo
   
   If rowSelect > mCArray.ItemCount Then grdData.row = mCArray.ItemCount
   grdData.row = rowSelect
   
   Call SetUI(Grid)
   FormDetailMode = Ready
   Call SetFormDetailMode(FormDetailMode)
   Call SetDetailByStatus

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mclsArray As clsReport
   Dim sCoh_no As String
   Dim erlngSout As Long

   '#############  Load Form Preview ################
   If Not frmPrintPreview Is Nothing Then Set frmPrintPreview = Nothing
   Set frmPrintPreview = New frmPreview
   
   Load frmPrintPreview
   Set mclsArray = New clsRepEMSFB04

   Set mclsArray.VSPrinter = frmPrintPreview.mSVSP

   Call mclsArray.AddParam(f122_data.GET_F122_ID, "F122_ID")
   Call mclsArray.AddParam(gCurrAppPartType, "PART_TYPE")

   '############# Preview Report ################
   If Not mclsArray.Previews(erlngSout) Then GoTo BEFORE_EXIT

   '############# Show Report ################
   Call Openform_Child(frmPrintPreview, frmMain.hwnd, True)
   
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

Private Sub cmdExit_Click()
   Call Me.Hide
   RaiseEvent UnloadForm
   Call Unload(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set f122_service = Nothing
   Set f122_data = Nothing
   Set f122_data_d = Nothing
   Set mCArray = Nothing
   Set mCGridEX = Nothing
End Sub
