VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.UserControl ACCU214_5 
   BackStyle       =   0  'Transparent
   ClientHeight    =   10260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12570
   ScaleHeight     =   10260
   ScaleWidth      =   12570
   Begin VB.Frame fraTab 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   4100
      Index           =   0
      Left            =   180
      TabIndex        =   0
      Top             =   540
      Width           =   11205
      Begin VB.Frame fraGrid 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดเอกสารอ้างอิงการนำส่งเงิน"
         Height          =   2175
         Index           =   1
         Left            =   90
         TabIndex        =   2
         Top             =   1800
         Width           =   11025
         Begin GridEX20.GridEX grdData 
            Height          =   1800
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   10785
            _ExtentX        =   19024
            _ExtentY        =   3175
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
            FormatStyle(1)  =   "ACCU214_5.ctx":0000
            FormatStyle(2)  =   "ACCU214_5.ctx":015C
            FormatStyle(3)  =   "ACCU214_5.ctx":020C
            FormatStyle(4)  =   "ACCU214_5.ctx":02C0
            FormatStyle(5)  =   "ACCU214_5.ctx":0398
            FormatStyle(6)  =   "ACCU214_5.ctx":0450
            FormatStyle(7)  =   "ACCU214_5.ctx":0530
            ImageCount      =   0
            PrinterProperties=   "ACCU214_5.ctx":0550
         End
      End
      Begin VB.CommandButton cmdTreasuryNo 
         Caption         =   "..."
         Height          =   320
         Left            =   4080
         TabIndex        =   1
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTreasuryNo 
         Height          =   315
         Left            =   2355
         TabIndex        =   4
         Top             =   180
         Width           =   1695
         _ExtentX        =   2990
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
      Begin EMS.SmartTextBox txtTreasuryAmt 
         Height          =   315
         Left            =   2355
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   900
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
      Begin EMS.SmartTextBox txtWdAmt 
         Height          =   315
         Left            =   2355
         TabIndex        =   6
         Top             =   1260
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   12582912
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtGF10 
         Height          =   315
         Left            =   9555
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   180
         Width           =   1290
         _ExtentX        =   2275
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
      Begin EMS.SmartTextBox txtGF15 
         Height          =   315
         Left            =   9555
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   900
         Width           =   1290
         _ExtentX        =   2275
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
      Begin EMS.SmartTextBox txtPayInDate 
         Height          =   315
         Left            =   6675
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   540
         Width           =   1290
         _ExtentX        =   2275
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
      Begin EMS.SmartTextBox txtGF13 
         Height          =   315
         Left            =   9555
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   540
         Width           =   1290
         _ExtentX        =   2275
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
      Begin EMS.SmartTextBox txtGF16 
         Height          =   315
         Left            =   9555
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1260
         Width           =   1290
         _ExtentX        =   2275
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
      Begin EMS.SmartTextBox txtPayInNo 
         Height          =   315
         Left            =   6675
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1260
         Width           =   1860
         _ExtentX        =   3281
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
      Begin EMS.SmartTextBox txtBgYear 
         Height          =   315
         Left            =   2355
         TabIndex        =   47
         TabStop         =   0   'False
         Top             =   540
         Width           =   810
         _ExtentX        =   1429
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtRoDate 
         Height          =   315
         Left            =   6675
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   900
         Width           =   1290
         _ExtentX        =   2275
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
      Begin EMS.SmartTextBox txtTreasuryRcpDate 
         Height          =   315
         Left            =   6675
         TabIndex        =   61
         TabStop         =   0   'False
         Top             =   180
         Width           =   1290
         _ExtentX        =   2275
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
      Begin VB.Label lblTreasuryRcpDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เงินเข้ากระทรวงการคลัง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4620
         TabIndex        =   62
         Top             =   240
         Width           =   1995
      End
      Begin VB.Label lblRoDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ผ่านรายการ RO"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5175
         TabIndex        =   63
         Top             =   960
         Width           =   1440
      End
      Begin VB.Label lblBgYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณที่เงินเข้าคลัง"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   48
         Top             =   600
         Width           =   1950
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ Pay in"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5775
         TabIndex        =   21
         Top             =   1320
         Width           =   840
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF16"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8700
         TabIndex        =   20
         Top             =   1320
         Width           =   780
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF13"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8700
         TabIndex        =   19
         Top             =   600
         Width           =   780
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ Pay in"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5820
         TabIndex        =   18
         Top             =   600
         Width           =   795
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF15"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8700
         TabIndex        =   17
         Top             =   960
         Width           =   780
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF10"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8700
         TabIndex        =   16
         Top             =   240
         Width           =   780
      End
      Begin VB.Label lblWdAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่ขอถอนคืน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   15
         Top             =   1320
         Width           =   1710
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่นำส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1080
         TabIndex        =   14
         Top             =   960
         Width           =   1230
      End
      Begin VB.Label lblRef_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงเอกสารการนำส่งเงินเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   2190
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H0080FFFF&
      Height          =   3075
      Index           =   3
      Left            =   300
      TabIndex        =   64
      Top             =   750
      Width           =   11385
      Begin VB.CommandButton cmdTransDate 
         Height          =   315
         Left            =   3210
         Style           =   1  'Graphical
         TabIndex        =   73
         TabStop         =   0   'False
         Top             =   390
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTransRecPos 
         Height          =   315
         Left            =   7395
         TabIndex        =   65
         Top             =   750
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
      Begin EMS.ComboSelect cboTransRecName 
         Height          =   315
         Left            =   7380
         TabIndex        =   66
         Top             =   390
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
         RoleName        =   "ผู้จัดทำ"
      End
      Begin EMS.SmartTextBox txtTransFoundName 
         Height          =   315
         Left            =   2115
         TabIndex        =   67
         Top             =   1470
         Width           =   3960
         _ExtentX        =   6985
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtTransGF15 
         Height          =   315
         Left            =   2115
         TabIndex        =   68
         Top             =   750
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin MSMask.MaskEdBox mskTransDate 
         Height          =   315
         Left            =   2115
         TabIndex        =   74
         Top             =   390
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtTransRemark 
         Height          =   680
         Left            =   7395
         TabIndex        =   32
         Top             =   1110
         Width           =   3510
         _ExtentX        =   6191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtTransFoundCode 
         Height          =   315
         Left            =   2115
         TabIndex        =   33
         Top             =   1110
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblTransRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   6645
         TabIndex        =   50
         Top             =   1170
         Width           =   675
      End
      Begin VB.Label lblTransFoundCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสศูนย์ต้นทุน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   960
         TabIndex        =   51
         Top             =   1170
         Width           =   1080
      End
      Begin VB.Label lblTransDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่โอนเงิน"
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
         Left            =   1170
         TabIndex        =   52
         Top             =   450
         Width           =   870
      End
      Begin VB.Label lblTransRecPos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6180
         TabIndex        =   72
         Top             =   810
         Width           =   1140
      End
      Begin VB.Label lblTransRecName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้บันทึก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6585
         TabIndex        =   71
         Top             =   450
         Width           =   735
      End
      Begin VB.Label lblTransGF15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF15"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1260
         TabIndex        =   70
         Top             =   810
         Width           =   780
      End
      Begin VB.Label lblTransFoundName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ส่วนราชการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1200
         TabIndex        =   69
         Top             =   1530
         Width           =   840
      End
   End
   Begin EMS_Control.SmartTab stbMainMenu 
      Height          =   450
      Left            =   0
      TabIndex        =   60
      Top             =   0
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
   Begin VB.Frame fraTab 
      BackColor       =   &H00C0C0FF&
      Height          =   3650
      Index           =   1
      Left            =   510
      TabIndex        =   39
      Top             =   540
      Width           =   10425
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Left            =   3740
         Style           =   1  'Graphical
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   760
         Width           =   375
      End
      Begin VB.OptionButton optN 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ไม่อนุมัติ"
         Height          =   285
         Left            =   2640
         TabIndex        =   41
         Top             =   1900
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.OptionButton optY 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อนุมัติ"
         Height          =   285
         Left            =   3810
         TabIndex        =   40
         Top             =   1900
         Width           =   1035
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   2610
         TabIndex        =   43
         Top             =   760
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   645
         Left            =   2610
         TabIndex        =   44
         Top             =   2660
         Width           =   6525
         _ExtentX        =   11509
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.ComboSelect cboApproveName 
         Height          =   315
         Left            =   2610
         TabIndex        =   22
         Top             =   1140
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
         RoleName        =   "ผู้บันทึกอนุมัติ /ไม่อนุมัติ"
      End
      Begin EMS.SmartTextBox txtApprovePos 
         Height          =   315
         Left            =   2610
         TabIndex        =   23
         Top             =   1520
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
      Begin EMS.SmartTextBox txtApproveDocNo 
         Height          =   315
         Left            =   2610
         TabIndex        =   24
         Top             =   410
         Width           =   3510
         _ExtentX        =   6191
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
      Begin EMS.SmartTextBox txtApproveAmt 
         Height          =   315
         Left            =   2610
         TabIndex        =   25
         Top             =   2280
         Width           =   2055
         _ExtentX        =   3625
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
      Begin VB.Label lblApproveAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่อนุมัติให้ถอนคืน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   510
         TabIndex        =   26
         Top             =   2340
         Width           =   2025
      End
      Begin VB.Label lblApproveDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1275
         TabIndex        =   27
         Top             =   440
         Width           =   1260
      End
      Begin VB.Label lblApprovePos 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้บันทึกอนุมัติ /ไม่อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   240
         TabIndex        =   28
         Top             =   1580
         Width           =   2295
      End
      Begin VB.Label lblDepartment 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่บันทึกอนุมัติ /ไม่อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   630
         TabIndex        =   29
         Top             =   820
         Width           =   1905
      End
      Begin VB.Label lblApproveName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้บันทึกอนุมัติ /ไม่อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   645
         TabIndex        =   30
         Top             =   1200
         Width           =   1890
      End
      Begin VB.Label lblApproveStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะการอนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1380
         TabIndex        =   31
         Top             =   1960
         Width           =   1155
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1860
         TabIndex        =   45
         Top             =   2720
         Width           =   675
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H008080FF&
      Height          =   3075
      Index           =   2
      Left            =   750
      TabIndex        =   34
      Top             =   1500
      Width           =   10605
      Begin EMS.SmartTextBox txtRecorePos 
         Height          =   315
         Left            =   1575
         TabIndex        =   35
         Top             =   630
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
      Begin EMS.ComboSelect cboRecoreName 
         Height          =   315
         Left            =   1575
         TabIndex        =   36
         Top             =   240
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
         RoleName        =   "ผู้จัดทำ"
      End
      Begin EMS.SmartTextBox txtSignatoryPos3 
         Height          =   315
         Left            =   6735
         TabIndex        =   37
         Top             =   1350
         Width           =   3480
         _ExtentX        =   6138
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
         Left            =   6735
         TabIndex        =   38
         Top             =   630
         Width           =   3480
         _ExtentX        =   6138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
         Left            =   6735
         TabIndex        =   53
         Top             =   990
         Width           =   3480
         _ExtentX        =   6138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.ComboSelect cboSignatoryName 
         Height          =   315
         Left            =   6735
         TabIndex        =   54
         Top             =   240
         Width           =   3480
         _ExtentX        =   6138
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
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   450
         TabIndex        =   46
         Top             =   660
         Width           =   1080
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   855
         TabIndex        =   55
         Top             =   270
         Width           =   675
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งบรรทัด 3"
         Height          =   195
         Left            =   5460
         TabIndex        =   56
         Top             =   1380
         Width           =   1230
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งบรรทัด 2"
         Height          =   195
         Left            =   5460
         TabIndex        =   57
         Top             =   1020
         Width           =   1230
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งบรรทัด 1"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5475
         TabIndex        =   58
         Top             =   660
         Width           =   1215
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้ลงนาม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5925
         TabIndex        =   59
         Top             =   300
         Width           =   765
      End
   End
End
Attribute VB_Name = "ACCU214_5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "ACCU214_5"
Private Const SCREEN_ID  As String = "ACCU214_5"
Private Const TITLE_NAME  As String = "ACCU214_5"
Private Enum COL
   RCP_BUDGET_YEAR
   RCP_DATE
   RCP_NO
   RCP_DESC
   RCP_AMT
   count
End Enum

Event InvlidPrecondition(ControlName As String)
Private iMode As Enum_ScrMode
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mClsJournal As clsAccJournal
Private mDocType As String
Private mRbWDId As String
Private mInvID As String
Private mInvNo As String
Private mBudgetYear As String
Private mSendTreasuryId As String
Private mWDAmt As String
Private mColl As Collection
Private mRefDocNo As String
Private mRefDocDate As String
Private mRCode As Long
Private bClearField As Boolean
Private mRevenueTypeId As String
Private mWDDocDate As String
Private mWdID As String

Public Property Get TransDate() As String
   TransDate = mskTransDate.Text
End Property

Public Property Let revenueTypeId(val As String)
    mRevenueTypeId = val
End Property
Public Property Let rcode(lVal As Long)
   mRCode = lVal
End Property
Public Property Get refDocNo() As String

End Property
Public Property Get RefDocDate() As String

End Property
Public Property Get SendTreasuryId() As String
   SendTreasuryId = mSendTreasuryId
End Property
Public Property Get wdAmt() As String
   wdAmt = UnFormat_Number(txtWDAmt.Text)
End Property

Public Property Set ClsLockUI(val As ClsLockUI)
   Set mLock = val
End Property
Public Property Let budgetYear(val As String)
   mBudgetYear = val
End Property
Public Property Get InvNo() As String
 '  InvNo = txtInvDocNo.Text
End Property

Public Property Get InvId() As String
 '  InvId = txtInvDocNo.tag
End Property


Public Property Let pRecName(val As String)
   cboRecoreName.Text = val
End Property

Public Property Let pRecPos(val As String)
   txtRecorePos.Text = val
End Property

Public Property Let pSignName(val As String)
   cboSignatoryName.Text = val
End Property

Public Property Let pSignPos1(val As String)
   txtSignatoryPos1.Text = val
End Property

Public Property Let pSignPos2(val As String)
   txtSignatoryPos2.Text = val
End Property

Public Property Let pSignPos3(val As String)
   txtSignatoryPos3.Text = val
End Property

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   Dim i As Integer
       
   With stbMainMenu
      Call .AddMenu("รายละเอียด")
      Call .AddMenu("รายละเอียดการอนุมัติ/ไม่อนุมัติ")
      Call .AddMenu("ลงชื่อ")
      Call .AddMenu("รายละเอียดการโอนเงิน")

   End With
   stbMainMenu.Top = 50
   stbMainMenu.Left = 0
   stbMainMenu.ZOrder (1)
   
   
   For i = 0 To fraTab.count - 1
      fraTab(i).Visible = False
      fraTab(i).Left = 0
      fraTab(i).Top = 380
      fraTab(i).Width = 11385
      fraTab(i).Height = 4100
      fraTab(i).BackColor = &HE8EFE0
      fraTab(i).BorderStyle = 1
   Next
   
   stbMainMenu.DrawImage
   stbMainMenu.ShowMenu
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
   
Dim i As Integer
   Call Set_TabMenu
   Call initGrid
   
   If Not gCboOfficer Is Nothing Then
      cboRecoreName.Clone = gCboOfficer
      cboRecoreName.LockLevel = cbsOffice
      cboSignatoryName.Clone = gCboOfficer
      cboSignatoryName.LockLevel = cbsOffice
      cboApproveName.Clone = gCboOfficer
      cboApproveName.LockLevel = cbsOffice
      cboTransRecName.Clone = gCboOfficer
      cboTransRecName.LockLevel = cbsOffice
   End If
   Call LoadP2PicCalen(cmdDate)
   
   Call SetCtrlProperty(txtTreasuryNo, i)
   Call SetCtrlProperty(cmdTreasuryNo, i)
   Call SetSmartTextBoxProperty(txtWDAmt, i, , eCurrency)
   Call SetCtrlProperty(stbMainMenu, i)
   
   Call SetSmartTextBoxProperty(txtApproveDocNo, i, , , 40)
   Call LoadP2PicCalen(cmdDate)
   Call SetCtrlProperty(mskDate, i)
   Call SetCtrlProperty(cmdDate, i)
   Call SetCtrlProperty(cboApproveName, i)
   Call SetSmartTextBoxProperty(txtApprovePos, i, , , 100)
   Call SetCtrlProperty(optN, i)
   Call SetCtrlProperty(optY, i)
   Call SetSmartTextBoxProperty(txtApproveAmt, i, , eCurrency)
   Call SetSmartTextBoxProperty(txtRemark, i, , , 250)

   Call SetCtrlProperty(cboRecoreName, i)
   Call SetSmartTextBoxProperty(txtRecorePos, i, , , 100)
   Call SetCtrlProperty(cboSignatoryName, i)
   Call SetSmartTextBoxProperty(txtSignatoryPos1, i, , , 100)
   Call SetSmartTextBoxProperty(txtSignatoryPos2, i, , , 100)
   Call SetSmartTextBoxProperty(txtSignatoryPos3, i, , , 100)
   
   Call LoadP2PicCalen(cmdTransDate)
   Call SetCtrlProperty(mskTransDate, i)
   Call SetCtrlProperty(cmdTransDate, i)
   Call SetSmartTextBoxProperty(txtTransGF15, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtTransFoundCode, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtTransFoundName, i, , , 150)
   Call SetCtrlProperty(cboTransRecName, i)
   Call SetSmartTextBoxProperty(txtTransRecPos, i, , , 100)
   Call SetSmartTextBoxProperty(txtTransRemark, i, , , 250)
   
   Call stbMainMenu.Click_Tab(0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub


Private Sub cboTransRecName_Change()
On Error GoTo ErrHandle
   txtTransRecPos.Text = cboTransRecName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboTransRecName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboTransRecName_Click()
On Error GoTo ErrHandle
   txtTransRecPos.Text = cboTransRecName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboTransRecName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTransDate_Click()
On Error GoTo ErrHandle
   Call ClickCalendar(mskTransDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdTransDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdTreasuryNo_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS220
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS220
   
   
   If Not AccValidate_Lengh(mBudgetYear, "ปีงบประมาณ", 4, 4, True) Then
      RaiseEvent InvlidPrecondition("txtBudgetYear")
      GoTo BEFORE_EXIT
   End If
   
   frm.P_REBENUETYPE_ID = mRevenueTypeId
   frm.P_BUDGET_YEAR = mBudgetYear
   frm.P_FROM_TRANS_PAGE = True
   
   Load frm
   frm.Show vbModal
   
   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
   
   txtTreasuryNo.Text = frm.P_REF_DOC_NO
   
   Call GetData
   

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTreasuryNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskTransDate_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskTransDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskTransDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optN_Click()
On Error GoTo ErrHandle
   
   Call SelectApprFlag
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optN_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optY_Click()
On Error GoTo ErrHandle
   
   Call SelectApprFlag
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optY_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectApprFlag()
On Error GoTo ErrHandle
   
   Dim sFlag As String
   
   If optN Then
      sFlag = FLAG_N
   ElseIf optY Then
      sFlag = FLAG_Y
   Else
      sFlag = ""
   End If
   
   Select Case sFlag
      Case FLAG_Y
         lblApproveAmt.ForeColor = &HFF0000
         txtApproveAmt.Locked = False
         txtApproveAmt.Text = txtWDAmt.Text
      Case FLAG_N
         lblApproveAmt.ForeColor = &H0
         txtApproveAmt.Locked = True
         txtApproveAmt.Text = ""
      Case Else
         lblApproveAmt.ForeColor = &H0
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectApprFlag")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim i As Long
      
   For i = 0 To fraTab.count - 1
      With fraTab(i)
         .Visible = False
      End With
   Next i
   fraTab(Index).Visible = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTreasuryNo_Change()
On Error GoTo ErrHandle
   Call ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTreasuryNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtTreasuryNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   Call GetData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTreasuryNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub UserControl_Initialize()
On Error GoTo ErrHandle
   
   Call SetUI
   Call Init_Usercontrol_Style
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UserControl_Initialize")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub UnloadControl()
On Error GoTo ErrHandle
   
   Call stbMainMenu.UsrTabTerminate_EX
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadControl")
   err.Raise gErrhandler.LastErrNo, "UnloadControl", gErrhandler.LastErrMsg
End Sub

Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle

   'cboEmpBBName.Enabled = bVal
   txtTreasuryNo.Locked = Not bVal
   cmdTreasuryNo.Enabled = bVal
   txtWDAmt.Locked = Not bVal
   cboRecoreName.Enabled = bVal
   txtRecorePos.Locked = Not bVal
   cboSignatoryName.Enabled = bVal
   txtSignatoryPos1.Locked = Not bVal
   txtSignatoryPos2.Locked = Not bVal
   txtSignatoryPos3.Locked = Not bVal
   
   '' Always Disable, Set Enable at SetModeApprove
   txtApproveDocNo.Locked = True
   mskDate.Enabled = False
   cmdDate.Enabled = False
   cboApproveName.Enabled = False
   txtApprovePos.Locked = True
   optN.Enabled = False
   optY.Enabled = False
   txtApproveAmt.Locked = True
   txtRemark.Locked = True
   
   '' Always Disable, Set Enable at SetModeTrans
   mskTransDate.Enabled = False
   cmdTransDate.Enabled = False
   txtTransGF15.Locked = True
   txtTransFoundCode.Locked = True
   txtTransFoundName.Locked = True
   cboTransRecName.Enabled = False
   txtTransRecPos.Locked = True
   txtTransRemark.Locked = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableCOntrol")
   err.Raise gErrhandler.LastErrNo, "EnableCOntrol", gErrhandler.LastErrMsg
End Sub



Public Function SetMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   iMode = sMode
   If sMode = Initial Then
      UserControl.Extender.TabStop = False
   Else
      UserControl.Extender.TabStop = True
   End If
   Select Case sMode
      Case Initial

         Call EnableControl(False)
      Case Add, edit

         Call EnableControl(True)
      Case Ready

         Call EnableControl(False)
   End Select


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode")
   err.Raise gErrhandler.LastErrNo, "SetMode", gErrhandler.LastErrMsg
End Function
Public Sub Init_Usercontrol_Style()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In UserControl
      If TypeOf ctrl Is CommandButton Then
            ctrl.MousePointer = 99
            ctrl.MouseIcon = LoadResPicture(102, vbResIcon)
      End If
   Next ctrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Usercontrol_Style")
   err.Raise gErrhandler.LastErrNo, "Init_Usercontrol_Style", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่ได้รับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชำระค่า", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)

   m_TotalWidth = 21
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid3")
   err.Raise gErrhandler.LastErrNo, "InitGrid3", gErrhandler.LastErrMsg
End Sub

Public Function AddVarInput(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle

   
   If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(txtPayInDate.Text), 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_NO", txtPayInNo.Text, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", "1") Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", "1") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_ID", mSendTreasuryId, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_NO", txtTreasuryNo.Text, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(txtPayInDate.Text), 0) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", Trim$(cboRecoreName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", Trim$(txtRecorePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_NAME", Trim$(cboSignatoryName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS1", Trim$(txtSignatoryPos1.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS2", Trim$(txtSignatoryPos2.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS3", Trim$(txtSignatoryPos3.Text)) Then GoTo BEFORE_EXIT
   AddVarInput = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarInput")
   err.Raise gErrhandler.LastErrNo, "AddVarInput", gErrhandler.LastErrMsg
End Function


Public Function ValidateData() As Boolean
On Error GoTo ErrHandle

   If Not AccValidate_Lengh(txtTreasuryNo.Text, "อ้างอิงเอกสารการนำส่งเงินเลขที่", 1, 20, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtTreasuryNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtWDAmt.Text, "จำนวนเงินที่ขอถอนคืน", True, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtWDAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If StrToDbl(txtWDAmt.Text) <= 0 Then
      Call MsgBox("จำนวนเงินที่ขอถอนคืน  ต้องมีค่ามากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtWDAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtWDAmt.Text)) > val(UnFormat_Number(txtTreasuryAmt.Text)) Then
      Call MsgBox("จำนวนเงินที่ขอถอนคืน ต้องไม่เกินจำนวนเงินที่นำส่ง โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtWDAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   If Not AccValidate_Lengh(cboRecoreName.Text, "ชื่อผู้จัดทำ", 1, 100, True) Or Not cls.AddCombo(cboRecoreName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboRecoreName.Enabled Then cboRecoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtRecorePos.Text, "ตำแหน่งผู้จัดทำ", 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtRecorePos.Enabled Then txtRecorePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboSignatoryName.Text, "ชื่อผู้ลงนาม", 1, 100, True) Or Not cls.AddCombo(cboSignatoryName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtSignatoryPos1.Text, "ตำแหน่งผู้ลงนาม", 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtSignatoryPos1.Enabled Then txtSignatoryPos1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Public Function ClearField(Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control
   If mLock.IsFilling Then GoTo BEFORE_EXIT
      
   For Each ctrl In UserControl.Controls
      If ctrl.name <> cboRecoreName.name And ctrl.name <> txtRecorePos.name And _
         ctrl.name <> cboSignatoryName.name And ctrl.name <> txtSignatoryPos1.name And _
         ctrl.name <> txtSignatoryPos2.name And ctrl.name <> txtSignatoryPos3.name Then
         If ctrl.name <> txtTreasuryNo.name Then
            Call ClearControlData(ctrl)
         Else
            If bClearHeader Then
               Call ClearControlData(ctrl)
            End If
         End If
      End If
   Next ctrl
   
   Call SelectApprFlag
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Function

Public Function Rebine(rcode As Long) As Boolean
On Error GoTo ErrHandle
   If Not RebineData(rcode) Then GoTo BEFORE_EXIT
   Call FocusGrid
   Rebine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
End Function


Private Function A2_GetSendTreasuryWD() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   
   Call mLock.LockFilling
   
   If Not AccValidate_Lengh(txtTreasuryNo.Text, "อ้างอิงเอกสารการนำส่งเงินเลขที่", 1, 20, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtTreasuryNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
    pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", mRbWDId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", txtTreasuryNo.Text) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetSendTreasuryWD", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtTreasuryNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call RebineData(rcode)
   
   A2_GetSendTreasuryWD = True
BEFORE_EXIT:
   Call mLock.UnLockFilling
   Exit Function
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetSendTreasuryWD")
   err.Raise gErrhandler.LastErrNo, "A2_GetSendTreasuryWD", gErrhandler.LastErrMsg
End Function

Private Function RebineData(sout As Long) As Boolean
On Error GoTo ErrHandle
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim tmpArr As CgrdArray
   Dim pData() As String
   Dim msg As String
   Dim fullname As String
   
   
   Set tmpArr = New CgrdArray
   Call tmpArr.Init(COL.count)
   Set mColl = New Collection
   
   mCArray.Clear
   Call mLock.LockFilling
   If val(gSaSc.SASDGetValue(sout, RET_CODE)) <> RET_OK Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sout, , , False) Then GoTo BEFORE_EXIT
   
   mWdID = SASDGetValue(gSaSc, sout, "WD_ID")
   mWDDocDate = SASDGetValue(gSaSc, sout, "WD_DOC_DATE")
   
   fullname = gSaSc.SASDGetValue(sout, "SEND_TREASURY_NO")
   If gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO") <> "" Then
      msg = "เอกสารอ้างอิงการนำส่งเงินเลขที่\n" & fullname & ""
      msg = msg & " มีการนำไปใช้อ้างอิงในการจัดทำเอกสารขอถอนคืนเงินเลขที่\n"
      msg = msg & gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO")
      msg = msg & " แล้ว ต้องการเลือกซ้ำหรือไม่"
      If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) <> vbYes Then
         bClearField = True
         Call ClearField
         GoTo BEFORE_EXIT
      End If
   End If

   txtWDAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "WD_AMT"), , , False)
   mWDDocDate = gSaSc.SASDGetValue(sout, "WD_DOC_DATE")
   txtTreasuryNo.Text = gSaSc.SASDGetValue(sout, "SEND_TREASURY_NO")
   txtTreasuryNo.tag = gSaSc.SASDGetValue(sout, "SEND_TREASURY_ID")
   mSendTreasuryId = gSaSc.SASDGetValue(sout, "SEND_TREASURY_ID")
   txtGF10.Text = gSaSc.SASDGetValue(sout, "GF10_NO")
   txtGF13.Text = gSaSc.SASDGetValue(sout, "GF13_NO")
   txtGF15.Text = gSaSc.SASDGetValue(sout, "GF15_NO")
   txtGF16.Text = gSaSc.SASDGetValue(sout, "GF16_NO")
   txtPayInNo.Text = gSaSc.SASDGetValue(sout, "PAY_IN_NO")
   txtPayInDate.Text = ThaiDate(gSaSc.SASDGetValue(sout, "PAY_IN_DATE"))
   txtTreasuryAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "SEND_TREASURY_AMT"))
   txtBgYear.Text = gSaSc.SASDGetValue(sout, "SEND_BUDGET_YEAR")
   txtRoDate.Text = ThaiDate(gSaSc.SASDGetValue(sout, "RO_DATE"))
   txtTreasuryRcpDate.Text = ThaiDate(gSaSc.SASDGetValue(sout, "TREASURY_RCP_DATE"))

   If gSaSc.SASDGetValue(sout, "REC_NAME") <> "" Then
      cboRecoreName.Text = gSaSc.SASDGetValue(sout, "REC_NAME")
      txtRecorePos.Text = gSaSc.SASDGetValue(sout, "REC_POS")
      cboSignatoryName.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_NAME")
      txtSignatoryPos1.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS1")
      txtSignatoryPos2.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS2")
      txtSignatoryPos3.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS3")
   End If
   
   RowCount = val(gSaSc.SASDGetValue(sout, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, sout) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.RCP_BUDGET_YEAR, "RCP_BUDGET_YEAR")
   Call cls.SetValue(COL.RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.RCP_DESC, "RCP_DESC")
   Call cls.SetValue(COL.RCP_NO, "RCP_NO")
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.RCP_BUDGET_YEAR) = cls.GetValue(COL.RCP_BUDGET_YEAR)
      pData(COL.RCP_AMT) = Format_Money(cls.GetValue(COL.RCP_AMT))
      pData(COL.RCP_DATE) = ThaiDate(cls.GetValue(COL.RCP_DATE))
      pData(COL.RCP_DESC) = cls.GetValue(COL.RCP_DESC)
      pData(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)

      mCArray.Add pData
   Next i
   
   '----------------------------APPROVE----------------------------------
   txtApproveDocNo.Text = SASDGetValue(gSaSc, sout, "HEAD_APPR_DOC_NO")
   mskDate.Text = IIf(gSaSc.SASDGetValue(sout, "HEAD_APPR_DATE") <> "", ThaiDate(gSaSc.SASDGetValue(sout, "HEAD_APPR_DATE")), gConstMskDate)
   cboApproveName.Text = gSaSc.SASDGetValue(sout, "HEAD_APPR_NAME")
   txtApprovePos.Text = gSaSc.SASDGetValue(sout, "HEAD_APPR_POS")
   
   optN.value = False
   optY.value = False
   If gSaSc.SASDGetValue(sout, "APPR_FLAG") <> "S" Then
      If gSaSc.SASDGetValue(sout, "APPR_FLAG") = "Y" Then
         optY.value = True
         txtApproveAmt.Text = Format_Money(SASDGetValue(gSaSc, sout, "HEAD_APPR_AMT"))
      ElseIf gSaSc.SASDGetValue(sout, "APPR_FLAG") = "N" Then
         optN.value = True
      End If
   End If
   txtRemark.Text = gSaSc.SASDGetValue(sout, "HEAD_APPR_REMARK")
   
   '-----------------------------------------------------------------------------
   
   '----------------------------TRANSFER-------------------------------
   mskTransDate.Text = IIf(SASDGetValue(gSaSc, sout, "TRANS_DATE") <> "", ThaiDate(SASDGetValue(gSaSc, sout, "TRANS_DATE")), gConstMskDate)
   txtTransGF15.Text = SASDGetValue(gSaSc, sout, "TRANS_GF15")
   txtTransFoundCode.Text = SASDGetValue(gSaSc, sout, "TRANS_FOUND_CODE")
   txtTransFoundName.Text = SASDGetValue(gSaSc, sout, "TRANS_FOUND_NAME")
   cboTransRecName.Text = SASDGetValue(gSaSc, sout, "TRANS_REC_NAME")
   txtTransRecPos.Text = SASDGetValue(gSaSc, sout, "TRANS_REC_POS")
   txtTransRemark.Text = SASDGetValue(gSaSc, sout, "TRANS_REMARK")
   
   '------------------------------------------------------------------------------
   
   RebineData = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call mLock.UnLockFilling
   Exit Function
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "RebineData")
   err.Raise gErrhandler.LastErrNo, "RebineData", gErrhandler.LastErrMsg
End Function

Private Sub FocusGrid()
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub
Private Sub GetData()
On Error GoTo ErrHandle
   If Not A2_GetSendTreasuryWD Then GoTo BEFORE_EXIT
   Call FocusGrid
   mLock.UnlockUI
   If txtWDAmt.Enabled And Not txtWDAmt.Locked Then txtWDAmt.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub



Private Sub cboRecoreName_Change()
On Error GoTo ErrHandle
   txtRecorePos.Text = cboRecoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecoreName_Click()
On Error GoTo ErrHandle
   txtRecorePos.Text = cboRecoreName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Click")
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

Private Sub cboApproveName_Change()
On Error GoTo ErrHandle
   txtApprovePos.Text = cboApproveName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApproveName_Click()
On Error GoTo ErrHandle
   txtApprovePos.Text = cboApproveName.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function ValidateDataApprove() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   If Not AccValidate_Lengh(txtApproveDocNo.Text, lblApproveDocNo.Caption, 1, 40, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(txtApproveDocNo)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Text, "วันที่บันทึกอนุมัติ /ไม่อนุมัติ", True, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(mskDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate.Text, ThaiDate(mWDDocDate), "วันที่บันทึกอนุมัติ /ไม่อนุมัติ", "วันที่จัดทำ", DATECMP_LESSER) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(mskDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboApproveName.Text, "ชื่อผู้บันทึกอนุมัติ /ไม่อนุมัติ", 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(cboApproveName)
      GoTo BEFORE_EXIT
   End If
   
    If Not AccValidate_Lengh(txtApprovePos.Text, "ตำแหน่งผู้บันทึกอนุมัติ /ไม่อนุมัติ", 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(txtApprovePos)
      GoTo BEFORE_EXIT
   End If
   
   If Not optN And Not optY Then
      MsgBox GetMsg(Missing_Data, "สถานะการอนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
   End If
   
   If optY Then
      If Not AccValidate_Number(txtApproveAmt.Text, lblApproveAmt.Caption, True) Then
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(1)
         Call CtrlSetFocus(txtApproveAmt)
         GoTo BEFORE_EXIT
      End If
      
      If val(txtApproveAmt.Text) > val(txtWDAmt.Text) Then
         MsgBox GetMsg(Invalid_Data, lblApproveAmt.Caption, "ต้องไม่เกิน" & lblWDAmt.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(1)
         Call CtrlSetFocus(txtApproveAmt)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtRemark.Text, "หมายเหตุ", 1, 250, False) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(txtRemark)
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboApproveName)
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   ValidateDataApprove = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataApprove")
   err.Raise gErrhandler.LastErrNo, "ValidateDataApprove", gErrhandler.LastErrMsg
End Function





Public Function AddVarApprove(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle

   Dim apprFlag As String
   
   If Not ValidateDataApprove Then GoTo BEFORE_EXIT
   
   If optN.value Then
      apprFlag = "N"
   ElseIf optY.value Then
      apprFlag = "Y"
   Else
      apprFlag = "S"
   End If

   If Not SASDAddVar(gSaSc, pSASD, "HEAD_APPR_NAME", Trim$(cboApproveName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HEAD_APPR_POS", Trim$(txtApprovePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HEAD_APPR_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HEAD_APPR_DOC_NO", Trim$(txtApproveDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HEAD_APPR_AMT", Unformat_Money(txtApproveAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "HEAD_APPR_REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_FLAG", apprFlag) Then GoTo BEFORE_EXIT
   AddVarApprove = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarApprove")
   err.Raise gErrhandler.LastErrNo, "AddVarApprove", gErrhandler.LastErrMsg
End Function
Public Function SetModeApprove()
On Error GoTo ErrHandle
   
   Call EnableControl(False)
   
   txtApproveDocNo.Locked = False
   mskDate.Enabled = True
   cmdDate.Enabled = True
   cboApproveName.Enabled = True
   txtApprovePos.Locked = False
   optN.Enabled = True
   optY.Enabled = True
   txtRemark.Locked = False
   Call stbMainMenu.Click_Tab(1)
   optY.value = True
   
   mLock.UnlockUI
   Call CtrlSetFocus(txtApproveDocNo)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeApprove")
   err.Raise gErrhandler.LastErrNo, "SetModeApprove", gErrhandler.LastErrMsg
End Function

Public Function AddVarTrans(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   
   AddVarTrans = False
   
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE", DateDMY2YMD(mskTransDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_GF15", Trim$(txtTransGF15.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_FOUND_CODE", Trim$(txtTransFoundCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_FOUND_NAME", Trim$(txtTransFoundName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_REC_NAME", Trim$(cboTransRecName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_REC_POS", Trim$(txtTransRecPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_REMARK", Trim$(txtTransRemark.Text)) Then GoTo BEFORE_EXIT
   
   AddVarTrans = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarTrans")
   err.Raise gErrhandler.LastErrNo, "AddVarTrans", gErrhandler.LastErrMsg
End Function

Public Function SetModeTrans()
On Error GoTo ErrHandle
   
   Call EnableControl(False)
   
   mskTransDate.Enabled = True
   cmdTransDate.Enabled = True
   txtTransGF15.Locked = False
   txtTransFoundCode.Locked = False
   txtTransFoundName.Locked = False
   cboTransRecName.Enabled = True
   txtTransRecPos.Locked = False
   txtTransRemark.Locked = False
   
   Call stbMainMenu.Click_Tab(3)
   
   mLock.UnlockUI
   Call CtrlSetFocus(mskTransDate)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeTrans")
   err.Raise gErrhandler.LastErrNo, "SetModeTrans", gErrhandler.LastErrMsg
End Function

Public Function ValidateDataTrans() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   ValidateDataTrans = False
   
   If Not AccValidate_Date(mskTransDate.Text, lblTransDate.Caption, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(mskTransDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransGF15.Text, lblTransGF15.Caption, 1, 10, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(txtTransGF15)
      GoTo BEFORE_EXIT
   End If
   
   If InStr(txtTransGF15.Text, "15") <> 1 Then
      MsgBox GetMsg(Invalid_Data, lblTransGF15.Caption, "ต้องขึ้นต้นด้วย 15"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(txtTransGF15)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransFoundCode.Text, lblTransFoundCode.Caption, 1, 20, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(txtTransFoundCode)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransFoundName.Text, lblTransFoundName.Caption, 1, 150, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(txtTransFoundName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboTransRecName.Text, lblTransRecName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(cboTransRecName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransRecPos.Text, lblTransRecPos.Caption, 1, 100, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(txtTransRecPos)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransRemark.Text, lblTransRemark.Caption, 0, 250, False) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (3)
      Call CtrlSetFocus(txtTransRemark)
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboTransRecName)
   If Not cls.Validate Then GoTo BEFORE_EXIT
   
   ValidateDataTrans = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataTrans")
   err.Raise gErrhandler.LastErrNo, "ValidateDataTrans", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
