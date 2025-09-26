VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.UserControl ACCU214_1 
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   4260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11970
   LockControls    =   -1  'True
   ScaleHeight     =   4260
   ScaleWidth      =   11970
   Begin VB.Frame fraTab 
      BackColor       =   &H0080C0FF&
      ForeColor       =   &H00000000&
      Height          =   4100
      Index           =   0
      Left            =   180
      TabIndex        =   4
      Top             =   300
      Width           =   11205
      Begin EMS.SmartTextBox txtTotalPay 
         Height          =   315
         Left            =   8640
         TabIndex        =   60
         TabStop         =   0   'False
         Top             =   1590
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtRecoupAmt 
         Height          =   315
         Left            =   8640
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   1230
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Frame fraGrid 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดการเปรียบเทียบการแจ้งหนี้กับการนำส่งเงิน"
         Height          =   1575
         Index           =   0
         Left            =   90
         TabIndex        =   6
         Top             =   2310
         Width           =   11025
         Begin GridEX20.GridEX grdData1 
            Height          =   1155
            Left            =   120
            TabIndex        =   7
            Top             =   285
            Width           =   10785
            _ExtentX        =   19024
            _ExtentY        =   2037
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
            FormatStyle(1)  =   "ACCU214_1.ctx":0000
            FormatStyle(2)  =   "ACCU214_1.ctx":015C
            FormatStyle(3)  =   "ACCU214_1.ctx":020C
            FormatStyle(4)  =   "ACCU214_1.ctx":02C0
            FormatStyle(5)  =   "ACCU214_1.ctx":0398
            FormatStyle(6)  =   "ACCU214_1.ctx":0450
            FormatStyle(7)  =   "ACCU214_1.ctx":0530
            ImageCount      =   0
            PrinterProperties=   "ACCU214_1.ctx":0550
         End
      End
      Begin VB.CommandButton cmdInvNo 
         Caption         =   "..."
         Height          =   320
         Left            =   4140
         TabIndex        =   5
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtInvDocNo 
         Height          =   315
         Left            =   2175
         TabIndex        =   8
         Top             =   150
         Width           =   1950
         _ExtentX        =   3440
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
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2175
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   870
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtDocDate 
         Height          =   315
         Left            =   2175
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1230
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox txtSendAmt 
         Height          =   315
         Left            =   8640
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   870
         Width           =   2055
         _ExtentX        =   3625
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
      Begin EMS.SmartTextBox txtRBWDAmt 
         Height          =   315
         Left            =   8640
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1950
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   12582912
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
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   4140
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   510
         Width           =   2730
         _ExtentX        =   4815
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
         Left            =   3420
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   510
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtAmt 
         Height          =   315
         Left            =   8640
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   510
         Width           =   2055
         _ExtentX        =   3625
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
      Begin EMS.SmartTextBox txtRenterType 
         Height          =   315
         Left            =   2175
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   510
         Width           =   1230
         _ExtentX        =   2170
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
      Begin EMS.SmartTextBox txtRefDocCnCc 
         Height          =   315
         Left            =   8640
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   150
         Width           =   2055
         _ExtentX        =   3625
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
      Begin EMS.SmartTextBox txtRentYearMonth 
         Height          =   315
         Left            =   2175
         TabIndex        =   62
         TabStop         =   0   'False
         Top             =   1590
         Width           =   1575
         _ExtentX        =   2778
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
      Begin EMS.SmartTextBox txtRentBgYear 
         Height          =   315
         Left            =   5295
         TabIndex        =   64
         TabStop         =   0   'False
         Top             =   1230
         Width           =   705
         _ExtentX        =   1244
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
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำปีงบประมาณ"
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
         Left            =   3300
         TabIndex        =   65
         Top             =   1290
         Width           =   1920
      End
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ค่าเช่าประจำเดือน / ปี"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   63
         Top             =   1650
         Width           =   1530
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   10740
         TabIndex        =   61
         Top             =   1650
         Width           =   285
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รวมเงินที่นำส่งและหักกลบลบหนี้"
         Height          =   195
         Left            =   6330
         TabIndex        =   59
         Top             =   1650
         Width           =   2265
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         Height          =   195
         Left            =   10740
         TabIndex        =   58
         Top             =   1290
         Width           =   285
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่หักกลบลบหนี้"
         Height          =   195
         Left            =   6660
         TabIndex        =   56
         Top             =   1290
         Width           =   1935
      End
      Begin VB.Label lblRef_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงใบแจ้งหนี้/ลดหนี้เลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   135
         TabIndex        =   14
         Top             =   210
         Width           =   1965
      End
      Begin VB.Label lblRefDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิงการนำส่งเงินของใบแจ้งหนี้เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5970
         TabIndex        =   54
         Top             =   210
         Width           =   2625
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10755
         TabIndex        =   23
         Top             =   2010
         Width           =   285
      End
      Begin VB.Label lblWdDescription 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่ต้องถอนคืน"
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
         Left            =   6765
         TabIndex        =   22
         Top             =   2010
         Width           =   1830
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10740
         TabIndex        =   21
         Top             =   930
         Width           =   285
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่นำส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7365
         TabIndex        =   20
         Top             =   930
         Width           =   1230
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10725
         TabIndex        =   19
         Top             =   570
         Width           =   285
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่แจ้งหนี้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7215
         TabIndex        =   18
         Top             =   570
         Width           =   1380
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่หนังสืออ้างอิง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   17
         Top             =   1290
         Width           =   1200
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่หนังสืออ้างอิง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   855
         TabIndex        =   16
         Top             =   930
         Width           =   1245
      End
      Begin VB.Label lblDivision 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1740
         TabIndex        =   15
         Top             =   570
         Width           =   360
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H00C0C0FF&
      Height          =   3650
      Index           =   2
      Left            =   510
      TabIndex        =   41
      Top             =   540
      Width           =   10425
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Left            =   3740
         Style           =   1  'Graphical
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   760
         Width           =   375
      End
      Begin VB.OptionButton optN 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ไม่อนุมัติ"
         Height          =   285
         Left            =   2640
         TabIndex        =   43
         Top             =   1900
         Value           =   -1  'True
         Width           =   1035
      End
      Begin VB.OptionButton optY 
         BackColor       =   &H00E8EFE0&
         Caption         =   "อนุมัติ"
         Height          =   285
         Left            =   3810
         TabIndex        =   42
         Top             =   1900
         Width           =   1035
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   2610
         TabIndex        =   45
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
         TabIndex        =   46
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
         TabIndex        =   51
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
         TabIndex        =   53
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
         TabIndex        =   82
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
         TabIndex        =   85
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
         TabIndex        =   84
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
         TabIndex        =   81
         Top             =   440
         Width           =   1260
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้บันทึกอนุมัติ /ไม่อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   240
         TabIndex        =   52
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
         TabIndex        =   50
         Top             =   820
         Width           =   1905
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้บันทึกอนุมัติ /ไม่อนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   645
         TabIndex        =   49
         Top             =   1200
         Width           =   1890
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะการอนุมัติ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1380
         TabIndex        =   48
         Top             =   1960
         Width           =   1155
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1860
         TabIndex        =   47
         Top             =   2720
         Width           =   675
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H0080FFFF&
      Height          =   3075
      Index           =   4
      Left            =   300
      TabIndex        =   66
      Top             =   750
      Width           =   11385
      Begin VB.CommandButton cmdTransDate 
         Height          =   315
         Left            =   3210
         Style           =   1  'Graphical
         TabIndex        =   75
         TabStop         =   0   'False
         Top             =   390
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTransRecPos 
         Height          =   315
         Left            =   7395
         TabIndex        =   67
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
         TabIndex        =   68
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
         TabIndex        =   69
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
         TabIndex        =   70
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
         TabIndex        =   76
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
         TabIndex        =   80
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
         TabIndex        =   83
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
         TabIndex        =   79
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
         TabIndex        =   78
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
         TabIndex        =   77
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
         TabIndex        =   74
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
         TabIndex        =   73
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
         TabIndex        =   72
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
         TabIndex        =   71
         Top             =   1530
         Width           =   840
      End
   End
   Begin EMS_Control.SmartTab stbMainMenu 
      Height          =   450
      Left            =   0
      TabIndex        =   26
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
      BackColor       =   &H00FFFFC0&
      ForeColor       =   &H00000000&
      Height          =   4100
      Index           =   1
      Left            =   150
      TabIndex        =   0
      Top             =   60
      Width           =   11205
      Begin GridEX20.GridEX grdData2_1 
         Height          =   1695
         Left            =   90
         TabIndex        =   3
         Top             =   150
         Width           =   11025
         _ExtentX        =   19447
         _ExtentY        =   2990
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
         FormatStyle(1)  =   "ACCU214_1.ctx":0728
         FormatStyle(2)  =   "ACCU214_1.ctx":0884
         FormatStyle(3)  =   "ACCU214_1.ctx":0934
         FormatStyle(4)  =   "ACCU214_1.ctx":09E8
         FormatStyle(5)  =   "ACCU214_1.ctx":0AC0
         FormatStyle(6)  =   "ACCU214_1.ctx":0B78
         FormatStyle(7)  =   "ACCU214_1.ctx":0C58
         ImageCount      =   0
         PrinterProperties=   "ACCU214_1.ctx":0C78
      End
      Begin VB.Frame fraGrid 
         BackColor       =   &H00E8EFE0&
         Caption         =   "รายละเอียดใบเสร็จรับเงิน"
         Height          =   2055
         Index           =   1
         Left            =   90
         TabIndex        =   1
         Top             =   1920
         Width           =   11025
         Begin GridEX20.GridEX grdData2_2 
            Height          =   1605
            Left            =   120
            TabIndex        =   2
            Top             =   330
            Width           =   10785
            _ExtentX        =   19024
            _ExtentY        =   2831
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
            FormatStyle(1)  =   "ACCU214_1.ctx":0E50
            FormatStyle(2)  =   "ACCU214_1.ctx":0FAC
            FormatStyle(3)  =   "ACCU214_1.ctx":105C
            FormatStyle(4)  =   "ACCU214_1.ctx":1110
            FormatStyle(5)  =   "ACCU214_1.ctx":11E8
            FormatStyle(6)  =   "ACCU214_1.ctx":12A0
            FormatStyle(7)  =   "ACCU214_1.ctx":1380
            ImageCount      =   0
            PrinterProperties=   "ACCU214_1.ctx":13A0
         End
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H008080FF&
      Height          =   3075
      Index           =   3
      Left            =   810
      TabIndex        =   28
      Top             =   600
      Width           =   10605
      Begin EMS.SmartTextBox txtRecorePos 
         Height          =   315
         Left            =   1575
         TabIndex        =   29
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
         TabIndex        =   30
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
         TabIndex        =   31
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
         TabIndex        =   32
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
         TabIndex        =   33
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
         TabIndex        =   34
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
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้ลงนาม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5925
         TabIndex        =   40
         Top             =   300
         Width           =   765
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
         TabIndex        =   39
         Top             =   660
         Width           =   1215
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งบรรทัด 2"
         Height          =   195
         Left            =   5460
         TabIndex        =   38
         Top             =   1020
         Width           =   1230
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งบรรทัด 3"
         Height          =   195
         Left            =   5460
         TabIndex        =   37
         Top             =   1380
         Width           =   1230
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
         TabIndex        =   36
         Top             =   270
         Width           =   675
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   450
         TabIndex        =   35
         Top             =   660
         Width           =   1080
      End
   End
End
Attribute VB_Name = "ACCU214_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
 Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "ACCU214_1"
Private Const SCREEN_ID = "ACCU214_1"
Private Const TITLE_NAME = "ACCU214_1"
Private Enum COL_1
   detail
   W_AMT
   V_AMT
   C_AMT
   O_AMT
   S_AMT
   VAT_AMT
   TOTAL_AMT
   INV_CNT
End Enum

Private Enum COL_2_1
   SEND_TRASURY_ID
   SEND_BUDGET_YEAR
   TREASURY_RCP_DATE
   SEND_TREASURY_NO
   PAY_IN_DATE
   RO_DATE
   PAY_IN_NO
   GF10
   GF13
   GF16
   GF15
   SEND_TREASURY_AMT
   SEND_CNT
End Enum

Private Enum COL_2_2
   RCP_BUDGET_YEAR
   RCP_NO
   RCP_DATE
   RCP_DESC
   RCP_AMT
   RCP_CNT
End Enum

Event InvlidPrecondition(ControlName As String)
Private iMode As Enum_ScrMode
Private mCArray1 As CgrdArray
Private mcArray2_1 As CgrdArray
Private mCArray2_2 As CgrdArray
Private mCGridEx1 As CGridEX
Private mCGridEx2_1 As CGridEX
Private mCGridEx2_2 As CGridEX
Private mClsJournal As clsAccJournal
Private mColl As Collection
Private mDocType As String
Private mRbWDId As String
Private mInvID As String
Private mInvNo As String
Private mBudgetYear As String
Private mWDDate As String
Private mRevenueTypeId As String
Private mWDAmt As String
Private mRefDocNo As String
Private mRefDocType As String
Private mRefDocDate As String
Private bClearField As Boolean
Private mWDDocDate As String
Private mWdID As String
Private mRCode As Long

Public Property Get TransDate() As String
   TransDate = mskTransDate.Text
End Property

Public Property Get RecorderName() As String
   RecorderName = mWDAmt
End Property

Public Property Let rcode(lVal As Long)
   mRCode = lVal
End Property

Public Property Get refDocType() As String
   refDocType = mRefDocType
End Property

Public Property Get wdAmt() As String
   wdAmt = mWDAmt
End Property

Public Property Get RbWdId() As String
   RbWdId = mRbWDId
End Property

Public Property Get refDocNo() As String

End Property

Public Property Get RefDocDate() As String

End Property

Public Property Let revenueTypeId(val As String)
    mRevenueTypeId = val
End Property

Public Property Get revenueTypeId() As String
   revenueTypeId = mRevenueTypeId
End Property

Public Property Set ClsLockUI(val As ClsLockUI)
   Set mLock = val
End Property

Public Property Let budgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Get InvNo() As String
   InvNo = txtInvDocNo.Text
End Property

Public Property Get InvId() As String
   InvId = txtInvDocNo.tag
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



Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle
   
   cmdInvNo.Enabled = bVal
   txtInvDocNo.Locked = Not bVal
   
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
         txtRefDocCnCc.Visible = False
         Call EnableControl(False)
      Case Add, edit
         txtRefDocCnCc.Visible = False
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

Private Sub cmdInvNo_Click()
On Error GoTo ErrHandle
  
   Dim frm As frmACCS218
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS218
   
      
   If Not AccValidate_Lengh(mBudgetYear, "ปีงบประมาณ", 4, 4, True) Then
      RaiseEvent InvlidPrecondition("txtBudgetYear")
      GoTo BEFORE_EXIT
   End If
   
   frm.pBudgetYear = mBudgetYear
   frm.pRevenueTypeId = mRevenueTypeId
   Load frm
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   txtInvDocNo.Text = frm.pInvNo
   txtInvDocNo.tag = frm.pRbWdId
   
   Call GetData
   

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInvNo_Click")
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

Private Sub grdData2_1_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Call FocusGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_1_RowColChange")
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
         txtApproveAmt.Text = txtRbWdAmt.Text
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



Private Sub txtInvDocNo_Change()
On Error GoTo ErrHandle
   Call ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtInvDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Function ClearField(Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   Dim ctrl As control
   
   If Not bClearField Then GoTo BEFORE_EXIT
   
   For Each ctrl In UserControl.Controls
      If ctrl.name <> cboRecoreName.name And ctrl.name <> txtRecorePos.name And _
         ctrl.name <> cboSignatoryName.name And ctrl.name <> txtSignatoryPos1.name And _
         ctrl.name <> txtSignatoryPos2.name And ctrl.name <> txtSignatoryPos3.name Then
         If ctrl.name <> txtInvDocNo.name Then
            Call ClearControlData(ctrl)
         Else
            If bClearHeader Then
               Call ClearControlData(ctrl)
            End If
         End If
      End If
   Next ctrl

   Call SelectApprFlag
   
   lblRefDocNo.Visible = False
   txtRefDocCnCc.Visible = False
   If mCArray1.ItemCount > 0 Then
      mCArray1.Clear
      mCGridEx1.Rebind
   End If
   
   If mcArray2_1.ItemCount > 0 Then
      mcArray2_1.Clear
      mCGridEx2_1.Rebind
   End If
   
   If mCArray2_2.ItemCount > 0 Then
      mCArray2_2.Clear
      mCGridEx2_2.Rebind
   End If
   
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

'Private Function A2_GetRentBide() As Boolean
'On Error GoTo ErrHandle
'   Dim pSASD As Long
'   Dim rcode As Long
'   Dim RowCount As Long
'   Dim Rowcount2 As Long
'   Dim sData As String
'   Dim i As Long
'   Dim j As Long
'   Dim pCode As String
'   Dim cls As clsPipeData
'   Dim cls2 As clsPipeData
'   Dim tmpArr As CgrdArray
'   Dim pData() As String
'
'   bClearField = False
'   Set tmpArr = New CgrdArray
'   Call tmpArr.init(COL_2_2.count)
'   Set mCOll = New Collection
'
'   pSASD = gSaSc.SASDAlloc
'
'   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtInvDocNo.Text) Then GoTo BEFORE_EXIT
'
'   If Not CallService(gSaSc, "A2_GetRentBide", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'
'   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
'   mCArray1.Clear
'   mcArray2_1.Clear
'   mCArray2_2.Clear
'   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
'   txtRenterType.Text = GetRenterTypeDesc(gSaSc.SASDGetValue(rcode, "RENTER_TYPE"))
'   txtRenterCode.Text = gSaSc.SASDGetValue(rcode, "RENTER_CODE")
'   txtRenterName.Text = Format_RenterName(gSaSc.SASDGetValue(rcode, "RENTER_TITLE_NAME"), _
'                     gSaSc.SASDGetValue(rcode, "RENTER_FIRST_NAME"), gSaSc.SASDGetValue(rcode, "RENTER_LAST_NAME"))
'   txtInvDocNo.tag = gSaSc.SASDGetValue(rcode, "RB_WD_ID")
'   mRbWDId = gSaSc.SASDGetValue(rcode, "RB_WD_ID")
'   txtInvDocNo.Text = gSaSc.SASDGetValue(rcode, "INV_DOC_NO")
'   mRefDocType = gSaSc.SASDGetValue(rcode, "REF_DOC_TYPE")
'   mRefDocNo = gSaSc.SASDGetValue(rcode, "INV_DOC_NO")
'   mRefDocDate = gSaSc.SASDGetValue(rcode, "INV_DOC_DATE")
'   mRevenueTypeId = gSaSc.SASDGetValue(rcode, "REVENUE_TYPE_ID")
'   txtDocNo.Text = gSaSc.SASDGetValue(rcode, "DOC_NO")
'   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(rcode, "DOC_DATE"))
'   txtAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "AMT"))
'   txtSendAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "SEND_AMT"))
'   txtRBWDAmt.Text = Format_Money(gSaSc.SASDGetValue(rcode, "RB_WD_AMT"))
'   mWDAmt = gSaSc.SASDGetValue(rcode, "RB_WD_AMT")
'
'   Set cls = New clsPipeData
'   Call cls.init(gSaSc, columnpipe, RowCount, COL_1.count, rcode)
'   Call cls.SetValue(COL_1.C_AMT, "C_AMT")
'   Call cls.SetValue(COL_1.detail, "DETAIL")
'   Call cls.SetValue(COL_1.O_AMT, "O_AMT")
'   Call cls.SetValue(COL_1.S_AMT, "S_AMT")
'   Call cls.SetValue(COL_1.W_AMT, "W_AMT")
'   Call cls.SetValue(COL_1.TOTAL_AMT, "TOTAL_AMT")
'   Call cls.SetValue(COL_1.V_AMT, "V_AMT")
'   For i = 0 To RowCount - 1
'      ReDim pData(0 To COL_1.count) As String
'      pData(COL_1.C_AMT) = Format_Money(cls.GetValue(COL_1.C_AMT))
'      pData(COL_1.O_AMT) = Format_Money(cls.GetValue(COL_1.O_AMT))
'      pData(COL_1.S_AMT) = Format_Money(cls.GetValue(COL_1.S_AMT))
'      pData(COL_1.W_AMT) = Format_Money(cls.GetValue(COL_1.W_AMT))
'      pData(COL_1.TOTAL_AMT) = Format_Money(cls.GetValue(COL_1.TOTAL_AMT))
'      pData(COL_1.V_AMT) = Format_Money(cls.GetValue(COL_1.V_AMT))
'      pData(COL_1.detail) = cls.GetValue(COL_1.detail)
'      mCArray1.Add pData
'   Next i
'
'
'   RowCount = val(gSaSc.SASDGetValue(rcode, "TAB_2_RC"))
'   Set cls = New clsPipeData
'   Call cls.init(gSaSc, RowPipe, RowCount, COL_2_1.count, rcode)
'
'   For i = 0 To RowCount - 1
'      ReDim pData(0 To COL_2_1.count) As String
'      Call cls.SetValue(i, "RECORD")
'      pData(COL_2_1.SEND_TRASURY_ID) = cls.GetValue(i)
'      pData(COL_2_1.SEND_TREASURY_NO) = cls.GetValue(i)
'      pData(COL_2_1.PAY_IN_DATE) = ThaiDate(cls.GetValue(i))
'      pData(COL_2_1.PAY_IN_NO) = cls.GetValue(i)
'      pData(COL_2_1.GF10) = cls.GetValue(i)
'      pData(COL_2_1.GF16) = cls.GetValue(i)
'      pData(COL_2_1.GF15) = cls.GetValue(i)
'      pData(COL_2_1.SEND_TREASURY_AMT) = Format_Money(cls.GetValue(i))
'      mcArray2_1.Add pData
'
'      mCArray2_2.Clear
'      Rowcount2 = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT[" & i & "]"))
'      Set cls2 = New clsPipeData
'      Call cls2.init(gSaSc, RowPipe, RowCount, COL_2_2.count, rcode)
'      For j = 0 To Rowcount2 - 1
'         Call cls2.SetValue(j, "RECORD[" & i & "]")
'         ReDim pData(0 To COL_2_2.count) As String
'         pData(COL_2_2.RCP_NO) = cls2.GetValue(j)
'         pData(COL_2_2.RCP_DESC) = cls2.GetValue(j)
'         pData(COL_2_2.RCP_AMT) = Format_Money(cls2.GetValue(j))
'         pData(COL_2_2.RCP_DATE) = ThaiDate(cls2.GetValue(j))
'         mCArray2_2.Add pData
'      Next j
'      Call CloneMarray(mCArray2_2, tmpArr)
'      mCOll.Add tmpArr
'
'   Next i
'   bClearField = True
'BEFORE_EXIT:
'   mCArray2_2.Clear
'   mCGridEx1.Rebind
'   mCGridEx2_1.Rebind
'   mCGridEx2_2.Rebind
'   Call CallSASDFree(gSaSc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSaSc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "A2_GetRentBide")
'   err.Raise gErrhandler.LastErrNo, "A2_GetRentBide", gErrhandler.LastErrMsg
'End Function

Private Function A2_GetRentBide() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim eofMsg As String
   
   bClearField = False
   
   pSASD = gSaSc.SASDAlloc
      
   If Not AccValidate_Lengh(txtInvDocNo.Text, "อ้างอิงใบแจ้งหนี้/ลดหนี้เลขที่", 1, 20, True) Then
      mLock.UnlockUI
      txtInvDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If gUser.ORG_CENTER = "Y" Then
         If mRevenueTypeId = "1" Then
            eofMsg = "ใบแจ้งหนี้ค่าเช่า (งานบำรุง)"
         ElseIf mRevenueTypeId = "2" Then
            eofMsg = "ใบแจ้งหนี้ค่าเช่า (งานก่อสร้าง)"
         End If
   Else
      eofMsg = ""
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", mRbWDId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtInvDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_GetRentBide", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , eofMsg) Then GoTo BEFORE_EXIT
   If Not RebineData(rcode) Then GoTo BEFORE_EXIT
   
   
BEFORE_EXIT:
   bClearField = True
   mLock.UnlockUI
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetRentBide")
   err.Raise gErrhandler.LastErrNo, "A2_GetRentBide", gErrhandler.LastErrMsg
End Function


Private Sub FocusGrid()
On Error GoTo ErrHandle
   Dim tmpArr As CgrdArray
   Dim row As Long
   
   Set tmpArr = New CgrdArray
   row = grdData2_1.row
   
   If row < 1 Or mcArray2_1.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   Call CloneMarray(mColl(row), mCArray2_2)
   mCGridEx2_2.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub GetData()
On Error GoTo ErrHandle
   Call A2_GetRentBide
   Call FocusGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub

Private Sub txtInvDocNo_KeyPress(KeyAscii As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "txtInvDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub UserControl_Initialize()
On Error GoTo ErrHandle

   Call SET_UI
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

Private Sub SET_UI()
On Error GoTo ErrHandle
Dim i As Integer
   
   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CgrdArray
   Set mCGridEx2_1 = New CGridEX
   Set mcArray2_1 = New CgrdArray
   Set mCGridEx2_2 = New CGridEX
   Set mCArray2_2 = New CgrdArray
   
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
   
   bClearField = True
   Call Set_TabMenu
   Call InitGrid1
   Call InitGrid2_1
   Call InitGrid2_2
      
   i = 0
   Call SetSmartTextBoxProperty(txtInvDocNo, i, , , 20)
   Call SetCtrlProperty(cmdInvNo, i)
   Call SetSmartTextBoxProperty(txtRefDocCnCc, i, True)
   Call SetSmartTextBoxProperty(txtRenterType, i, True)
   Call SetSmartTextBoxProperty(txtRenterCode, i, True, , 5)
   Call SetSmartTextBoxProperty(txtRenterName, i, True)
   Call SetSmartTextBoxProperty(txtDocNO, i, True)
   Call SetSmartTextBoxProperty(txtDocDate, i, True)
   Call SetSmartTextBoxProperty(txtAmt, i, True)
   Call SetSmartTextBoxProperty(txtSendAmt, i, True)
   Call SetSmartTextBoxProperty(txtRbWdAmt, i, True)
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
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub


Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   Dim i As Integer
   
   With stbMainMenu
      Call .AddMenu("รายละเอียด")
      Call .AddMenu("รายละเอียดการนำส่งเงิน")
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
      fraTab(i).Height = 4100 '3450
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


Private Sub InitGrid1()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส W", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส V", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส C", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส O", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส S", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Vat", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวม", 3, jgexAlignRight)
   
   m_TotalWidth = 24
   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 350)
   Call mCArray1.Init(COL_1.INV_CNT)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)

   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   grdData1.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2_1()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData2_1, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงการนำส่ง", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้าคลัง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้ากระทรวงการคลัง", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารนำส่งเงินเลขที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ Pay in", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ RO", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ Pay in", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF10", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF13", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF16", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData2_1, m_GXColumns, m_TotalWidth, 350)
   Call mcArray2_1.Init(COL_2_1.SEND_CNT)
   Call mCGridEx2_1.InitObject(grdData2_1, mcArray2_1, , False)

   mCGridEx2_1.AutoSortColumn = False
   mCGridEx2_1.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2_1")
   err.Raise gErrhandler.LastErrNo, "InitGrid2_1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2_2()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData2_2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่ได้รับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชำระค่า", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)

   m_TotalWidth = 21
   Call CrateGrid(grdData2_2, m_GXColumns, m_TotalWidth, 350)
   Call mCArray2_2.Init(5)
   Call mCGridEx2_2.InitObject(grdData2_2, mCArray2_2, , False)

   mCGridEx2_2.AutoSortColumn = False
   mCGridEx2_2.NotColumnResize = False
   grdData2_2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2_2")
   err.Raise gErrhandler.LastErrNo, "InitGrid2_2", gErrhandler.LastErrMsg
End Sub

Public Sub UnloadControl()
On Error GoTo ErrHandle
   
   Call stbMainMenu.UsrTabTerminate_EX
   Set mCArray1 = Nothing
   Set mcArray2_1 = Nothing
   Set mCArray2_2 = Nothing
   Set mCGridEx1 = Nothing
   Set mCGridEx2_1 = Nothing
   Set mCGridEx2_2 = Nothing
   Set mLock = Nothing
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadControl")
   err.Raise gErrhandler.LastErrNo, "UnloadControl", gErrhandler.LastErrMsg
End Sub

Private Function RebineData(sout As Long) As Boolean
On Error GoTo ErrHandle
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim tmpArr As CgrdArray
   Dim tmpArr2 As CgrdArray
   Dim pData() As String
   Dim sDocNo As String
   Dim msg As String
   
   Set tmpArr = New CgrdArray
   Call tmpArr.Init(COL_2_2.RCP_CNT)
   Set tmpArr2 = New CgrdArray
   Call tmpArr2.Init(COL_2_2.RCP_CNT)
   Set mColl = New Collection
   
   mCArray1.Clear
   mcArray2_1.Clear
   mCArray2_2.Clear
   
   bClearField = False
   If val(gSaSc.SASDGetValue(sout, RET_CODE)) <> RET_OK Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sout, , , False) Then GoTo BEFORE_EXIT
    
   mWdID = SASDGetValue(gSaSc, sout, "WD_ID")
   mWDDocDate = SASDGetValue(gSaSc, sout, "WD_DOC_DATE")
   
   sDocNo = gSaSc.SASDGetValue(sout, "INV_DOC_NO")
   
   If gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO") <> "" Then
      msg = "เอกสารอ้างอิงใบแจ้งหนี้เลขที่\n" & sDocNo & ""
      msg = msg & "\nมีการนำไปใช้อ้างอิงในการจัดทำเอกสารขอถอนคืนเงินเลขที่ "
      msg = msg & gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO")
      msg = msg & " แล้ว\nต้องการเลือกซ้ำหรือไม่"
      If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) <> vbYes Then
         bClearField = True
         Call ClearField
         GoTo BEFORE_EXIT
      End If
   End If
      
   RowCount = val(gSaSc.SASDGetValue(sout, "ROW_COUNT"))
   txtInvDocNo.Text = gSaSc.SASDGetValue(sout, "TYPE_DOC_NO")
   If txtInvDocNo.Text = "" Then txtInvDocNo.Text = gSaSc.SASDGetValue(sout, "INV_DOC_NO")
   
   If gSaSc.SASDGetValue(sout, "REF_DOC_NO") <> "" Then
      lblRefDocNo.Visible = True
      txtRefDocCnCc.Visible = True
      txtRefDocCnCc.Text = gSaSc.SASDGetValue(sout, "REF_DOC_NO")
   Else
      lblRefDocNo.Visible = False
      txtRefDocCnCc.Visible = False
      
   End If
   txtRenterType.Text = GetRenterTypeDesc(gSaSc.SASDGetValue(sout, "RENTER_TYPE"))
   txtRenterCode.Text = gSaSc.SASDGetValue(sout, "RENTER_CODE")
   txtRenterName.Text = Format_RenterName(gSaSc.SASDGetValue(sout, "RENTER_TITLE_NAME"), _
                     gSaSc.SASDGetValue(sout, "RENTER_FIRST_NAME"), gSaSc.SASDGetValue(sout, "RENTER_LAST_NAME"))
   txtInvDocNo.tag = gSaSc.SASDGetValue(sout, "RB_WD_ID")
   mRbWDId = gSaSc.SASDGetValue(sout, "RB_WD_ID")
   mRefDocType = gSaSc.SASDGetValue(sout, "REF_DOC_TYPE")
   mRefDocNo = gSaSc.SASDGetValue(sout, "INV_DOC_NO")
   mRefDocDate = gSaSc.SASDGetValue(sout, "INV_DOC_DATE")
   mRevenueTypeId = gSaSc.SASDGetValue(sout, "REVENUE_TYPE_ID")
   txtDocNO.Text = gSaSc.SASDGetValue(sout, "SK_DOC_NO")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(sout, "SK_DOC_DATE"))
   txtRentBgYear.Text = gSaSc.SASDGetValue(sout, "RENT_BUDGET_YEAR")
   txtRentYearMonth.Text = gSaSc.SASDGetValue(sout, "RENT_YEAR_MONTH")
   txtAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "INV_AMT"))
   txtSendAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "SEND_AMT"))
   txtRbWdAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "RB_WD_AMT"))
   mWDDocDate = gSaSc.SASDGetValue(sout, "WD_DOC_DATE")
   txtRecoupAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "RECOUP_AMT"))
   txtTotalPay.Text = Format_Money(gSaSc.SASDGetValue(sout, "TOTAL_PAY_AMT"))
   
   If gSaSc.SASDGetValue(sout, "REC_NAME") <> "" Then
      cboRecoreName.Text = gSaSc.SASDGetValue(sout, "REC_NAME")
      txtRecorePos.Text = gSaSc.SASDGetValue(sout, "REC_POS")
      cboSignatoryName.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_NAME")
      txtSignatoryPos1.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS1")
      txtSignatoryPos2.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS2")
      txtSignatoryPos3.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS3")
   End If
   
      
   mWDAmt = gSaSc.SASDGetValue(sout, "RB_WD_AMT")

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_1.INV_CNT, sout)
   
   Call cls.SetValue(COL_1.detail, "DETAIL")
   Call cls.SetValue(COL_1.W_AMT, "W_AMT")
   Call cls.SetValue(COL_1.V_AMT, "V_AMT")
   Call cls.SetValue(COL_1.C_AMT, "C_AMT")
   Call cls.SetValue(COL_1.O_AMT, "O_AMT")
   Call cls.SetValue(COL_1.S_AMT, "S_AMT")
   Call cls.SetValue(COL_1.VAT_AMT, "VAT_AMT")
   Call cls.SetValue(COL_1.TOTAL_AMT, "TOTAL_AMT")
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL_1.INV_CNT) As String
      pData(COL_1.detail) = cls.GetValue(COL_1.detail)
      pData(COL_1.W_AMT) = Format_Money(cls.GetValue(COL_1.W_AMT))
      pData(COL_1.V_AMT) = Format_Money(cls.GetValue(COL_1.V_AMT))
      pData(COL_1.C_AMT) = Format_Money(cls.GetValue(COL_1.C_AMT))
      pData(COL_1.O_AMT) = Format_Money(cls.GetValue(COL_1.O_AMT))
      pData(COL_1.S_AMT) = Format_Money(cls.GetValue(COL_1.S_AMT))
      pData(COL_1.VAT_AMT) = Format_Money(cls.GetValue(COL_1.VAT_AMT))
      pData(COL_1.TOTAL_AMT) = Format_Money(cls.GetValue(COL_1.TOTAL_AMT))
      mCArray1.Add pData
   Next i


   RowCount = val(gSaSc.SASDGetValue(sout, "TAB_2_RC"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, COL_2_1.SEND_CNT, sout)

   For i = 0 To RowCount - 1
      ReDim pData(0 To COL_2_1.SEND_CNT) As String
      Call cls.SetValue(i, "RECORD")
      
      pData(COL_2_1.SEND_TRASURY_ID) = cls.GetValue(i)
      pData(COL_2_1.SEND_BUDGET_YEAR) = cls.GetValue(i)
      pData(COL_2_1.TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL_2_1.SEND_TREASURY_NO) = cls.GetValue(i)
      pData(COL_2_1.PAY_IN_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL_2_1.RO_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL_2_1.PAY_IN_NO) = cls.GetValue(i)
      pData(COL_2_1.GF10) = cls.GetValue(i)
      pData(COL_2_1.GF13) = cls.GetValue(i)
      pData(COL_2_1.GF16) = cls.GetValue(i)
      pData(COL_2_1.GF15) = cls.GetValue(i)
      pData(COL_2_1.SEND_TREASURY_AMT) = Format_Money(cls.GetValue(i))
      mcArray2_1.Add pData
      
      
      Set tmpArr = New CgrdArray
      Call tmpArr.Init(COL_2_2.RCP_CNT)
      Set tmpArr2 = New CgrdArray
      Call tmpArr2.Init(COL_2_2.RCP_CNT)
      
      rowcount2 = val(gSaSc.SASDGetValue(sout, "ROW_COUNT[" & i & "]"))
      Set cls2 = New clsPipeData
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_2_2.RCP_CNT, sout)
      For j = 0 To rowcount2 - 1
         Call cls2.SetValue(j, "RECORD[" & i & "]")
         ReDim pData(0 To COL_2_2.RCP_CNT) As String
         pData(COL_2_2.RCP_BUDGET_YEAR) = cls2.GetValue(j)
         pData(COL_2_2.RCP_NO) = cls2.GetValue(j)
         pData(COL_2_2.RCP_DATE) = ThaiDate(cls2.GetValue(j))
         pData(COL_2_2.RCP_DESC) = cls2.GetValue(j)
         pData(COL_2_2.RCP_AMT) = Format_Money(cls2.GetValue(j))
         tmpArr.Add pData
      Next j
      Call CloneMarray(tmpArr, tmpArr2)
      mColl.Add tmpArr2
      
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
   
   '------------------------------------------------------------------------------
   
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
   bClearField = True
   mCArray2_2.Clear
   mCGridEx1.Rebind
   mCGridEx2_1.Rebind
   mCGridEx2_2.Rebind
   Set cls = Nothing
   Set cls2 = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Set cls2 = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "RebineDAta")
   err.Raise gErrhandler.LastErrNo, "RebineDAta", gErrhandler.LastErrMsg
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


Public Function AddVarInput(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
   
   For i = 1 To mcArray2_1.ItemCount
      If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(mcArray2_1(i, COL_2_1.PAY_IN_DATE)), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_NO", mcArray2_1(i, COL_2_1.SEND_TREASURY_NO), i - 1) Then GoTo BEFORE_EXIT
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", mcArray2_1.ItemCount) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", "1") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSaSc, pSASD, "RB_WD_ID", mRbWDId, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_NO", txtInvDocNo.Text, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_DATE", mRefDocDate, 0) Then GoTo BEFORE_EXIT
   
   
   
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
   
   Dim cls As clsValidateCboOfficer
   
   If Not AccValidate_Lengh(txtInvDocNo.Text, "อ้างอิงใบแจ้งหนี้/ลดหนี้เลขที่", 1, 20, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtInvDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtInvDocNo.tag = "" Then
      If Not A2_GetRentBide Then
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(0)
         txtInvDocNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Set cls = New clsValidateCboOfficer
   If Not AccValidate_Lengh(cboRecoreName.Text, "ชื่อผู้จัดทำ", 1, 100, True) Or Not cls.AddCombo(cboRecoreName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(3)
      If cboRecoreName.Enabled Then cboRecoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtRecorePos.Text, "ตำแหน่งผู้จัดทำ", 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(3)
      If txtRecorePos.Enabled Then txtRecorePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboSignatoryName.Text, "ชื่อผู้ลงนาม", 1, 100, True) Or Not cls.AddCombo(cboSignatoryName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(3)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not AccValidate_Lengh(txtSignatoryPos1.Text, "ตำแหน่งผู้ลงนาม", 1, 100, True) Then
      mLock.UnlockUI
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
   Call stbMainMenu.Click_Tab(2)
   optY.value = True
   
   mLock.UnlockUI
   Call CtrlSetFocus(txtApproveDocNo)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeApprove")
   err.Raise gErrhandler.LastErrNo, "SetModeApprove", gErrhandler.LastErrMsg
End Function

Public Function ValidateDataApprove() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   If Not AccValidate_Lengh(txtApproveDocNo.Text, lblApproveDocNo.Caption, 1, 40, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      Call CtrlSetFocus(txtApproveDocNo)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Text, "วันที่บันทึกอนุมัติ /ไม่อนุมัติ", True, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      Call CtrlSetFocus(mskDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate.Text, ThaiDate(mWDDocDate), "วันที่บันทึกอนุมัติ /ไม่อนุมัติ", "วันที่จัดทำ", DATECMP_LESSER) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      Call CtrlSetFocus(mskDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboApproveName.Text, "ชื่อผู้บันทึกอนุมัติ /ไม่อนุมัติ", 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      Call CtrlSetFocus(cboApproveName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtApprovePos.Text, "ตำแหน่งผู้บันทึกอนุมัติ /ไม่อนุมัติ", 1, 100, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      Call CtrlSetFocus(txtApprovePos)
      GoTo BEFORE_EXIT
   End If
   
   If Not optN And Not optY Then
      MsgBox GetMsg(Missing_Data, "สถานะการอนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      GoTo BEFORE_EXIT
   End If
   
   If optY Then
      If Not AccValidate_Number(txtApproveAmt.Text, lblApproveAmt.Caption, True) Then
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(2)
         Call CtrlSetFocus(txtApproveAmt)
         GoTo BEFORE_EXIT
      End If
      
      If val(txtApproveAmt.Text) > val(txtRbWdAmt.Text) Then
         MsgBox GetMsg(Invalid_Data, lblApproveAmt.Caption, "ต้องไม่เกิน" & lblWdDescription.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(2)
         Call CtrlSetFocus(txtApproveAmt)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtRemark.Text, "หมายเหตุ", 1, 250, False) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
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
   
   Call stbMainMenu.Click_Tab(4)
   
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
      stbMainMenu.Click_Tab (4)
      Call CtrlSetFocus(mskTransDate)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransGF15.Text, lblTransGF15.Caption, 1, 10, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (4)
      Call CtrlSetFocus(txtTransGF15)
      GoTo BEFORE_EXIT
   End If
   
   If InStr(txtTransGF15.Text, "15") <> 1 Then
      MsgBox GetMsg(Invalid_Data, lblTransGF15.Caption, "ต้องขึ้นต้นด้วย 15"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      stbMainMenu.Click_Tab (4)
      Call CtrlSetFocus(txtTransGF15)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransFoundCode.Text, lblTransFoundCode.Caption, 1, 20, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (4)
      Call CtrlSetFocus(txtTransFoundCode)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransFoundName.Text, lblTransFoundName.Caption, 1, 150, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (4)
      Call CtrlSetFocus(txtTransFoundName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboTransRecName.Text, lblTransRecName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (4)
      Call CtrlSetFocus(cboTransRecName)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransRecPos.Text, lblTransRecPos.Caption, 1, 100, True) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (4)
      Call CtrlSetFocus(txtTransRecPos)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtTransRemark.Text, lblTransRemark.Caption, 0, 250, False) Then
      mLock.UnlockUI
      stbMainMenu.Click_Tab (4)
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

Private Sub UserControl_Terminate()
   Call stbMainMenu.UsrTabTerminate_EX
   Set mCArray1 = Nothing
   Set mcArray2_1 = Nothing
   Set mCArray2_2 = Nothing
   Set mLock = Nothing
End Sub

Public Function OnListWarning(refDocNo As String) As Boolean
On Error GoTo ErrHandle
   
   Call SetMode(Add)
   txtInvDocNo.Text = refDocNo
   Call GetData

   OnListWarning = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnListWarning")
   err.Raise gErrhandler.LastErrNo, "OnListWarning", gErrhandler.LastErrMsg
End Function

