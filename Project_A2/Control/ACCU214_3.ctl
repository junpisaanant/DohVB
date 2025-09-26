VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.UserControl ACCU214_3 
   BackStyle       =   0  'Transparent
   ClientHeight    =   10755
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14310
   ForeColor       =   &H00FFFFFF&
   LockControls    =   -1  'True
   ScaleHeight     =   10755
   ScaleWidth      =   14310
   Begin VB.Frame fraTab 
      BackColor       =   &H00C0FFFF&
      ForeColor       =   &H00000000&
      Height          =   4605
      Index           =   0
      Left            =   690
      TabIndex        =   0
      Top             =   990
      Width           =   11685
      Begin VB.CommandButton cmdBailDocNo 
         Caption         =   "..."
         Height          =   320
         Left            =   4800
         TabIndex        =   1
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDocDate 
         Height          =   315
         Left            =   1995
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   540
         Width           =   1030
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
         Left            =   7095
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1980
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtDifAmt 
         Height          =   315
         Left            =   7095
         TabIndex        =   4
         Top             =   2340
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtCreditorAddr 
         Height          =   680
         Left            =   7095
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1260
         Width           =   4245
         _ExtentX        =   7488
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtCrtBailDocNo 
         Height          =   315
         Left            =   1995
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   180
         Width           =   2775
         _ExtentX        =   4895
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
      Begin EMS.SmartTextBox txtCreditorName 
         Height          =   315
         Left            =   7095
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   900
         Width           =   4245
         _ExtentX        =   7488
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
      Begin EMS.SmartTextBox txtBailType 
         Height          =   315
         Left            =   7095
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   540
         Width           =   4245
         _ExtentX        =   7488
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
         Left            =   1995
         TabIndex        =   81
         TabStop         =   0   'False
         Top             =   900
         Width           =   2775
         _ExtentX        =   4895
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
      Begin EMS.SmartTextBox txtPayInNo 
         Height          =   315
         Left            =   1995
         TabIndex        =   82
         TabStop         =   0   'False
         Top             =   1260
         Width           =   2775
         _ExtentX        =   4895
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
      Begin EMS.SmartTextBox txtPayInDate 
         Height          =   315
         Left            =   1995
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   1620
         Width           =   1030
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
      Begin EMS.SmartTextBox txtGf10 
         Height          =   315
         Left            =   1995
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   1980
         Width           =   1755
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
      Begin EMS.SmartTextBox txtGf13 
         Height          =   315
         Left            =   1995
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   2340
         Width           =   1755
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
      Begin EMS.SmartTextBox txtGf16 
         Height          =   315
         Left            =   1995
         TabIndex        =   54
         TabStop         =   0   'False
         Top             =   2700
         Width           =   1755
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
      Begin EMS.SmartTextBox txtGf15 
         Height          =   315
         Left            =   1995
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   3060
         Width           =   1755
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
      Begin EMS.SmartTextBox txtSendBgYear 
         Height          =   315
         Left            =   7470
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   180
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
      Begin EMS.SmartTextBox txtRODate 
         Height          =   315
         Left            =   3720
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   1620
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
      Begin EMS.SmartTextBox txtRecDate 
         Height          =   315
         Left            =   10305
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   180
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
      Begin VB.Label lblRecDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เงินเข้ากระทรวงการคลัง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8215
         TabIndex        =   59
         Top             =   240
         Width           =   1995
      End
      Begin VB.Label lblRoDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ RO"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3075
         TabIndex        =   60
         Top             =   1680
         Width           =   600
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
         Left            =   5460
         TabIndex        =   61
         Top             =   240
         Width           =   1950
      End
      Begin VB.Label lblGF15 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF15"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1170
         TabIndex        =   62
         Top             =   3120
         Width           =   780
      End
      Begin VB.Label lblGF16 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF16"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1170
         TabIndex        =   63
         Top             =   2760
         Width           =   780
      End
      Begin VB.Label lblGF13 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF13"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1170
         TabIndex        =   64
         Top             =   2400
         Width           =   780
      End
      Begin VB.Label lblGF10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ GF10"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1170
         TabIndex        =   65
         Top             =   2040
         Width           =   780
      End
      Begin VB.Label lblPayInDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ Pay in"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1155
         TabIndex        =   50
         Top             =   1680
         Width           =   795
      End
      Begin VB.Label lblPayInNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ Pay in"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1110
         TabIndex        =   48
         Top             =   1320
         Width           =   840
      End
      Begin VB.Label lblSendNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เอกสารนำส่งเงินเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   435
         TabIndex        =   83
         Top             =   960
         Width           =   1515
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6495
         TabIndex        =   84
         Top             =   600
         Width           =   555
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "สัญญา / ประกาศเลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   420
         TabIndex        =   14
         Top             =   240
         Width           =   1530
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ที่อยู่ผู้ประกัน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6150
         TabIndex        =   13
         Top             =   1260
         Width           =   900
      End
      Begin VB.Label Label1 
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้ประกัน"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6255
         TabIndex        =   12
         Top             =   930
         Width           =   795
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9375
         TabIndex        =   11
         Top             =   2400
         Width           =   285
      End
      Begin VB.Label lblDifAmt 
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
         Left            =   5325
         TabIndex        =   10
         Top             =   2400
         Width           =   1710
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9375
         TabIndex        =   9
         Top             =   2040
         Width           =   285
      End
      Begin VB.Label lblSendAmt 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินที่นำส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5805
         TabIndex        =   8
         Top             =   2040
         Width           =   1230
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1470
         TabIndex        =   7
         Top             =   600
         Width           =   480
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H00C0C0FF&
      Height          =   3650
      Index           =   1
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
         TabIndex        =   47
         Top             =   2720
         Width           =   675
      End
   End
   Begin VB.Frame fraTab 
      BackColor       =   &H0080FFFF&
      Height          =   3075
      Index           =   3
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
         TabIndex        =   52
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
   Begin VB.Frame fraTab 
      BackColor       =   &H008080FF&
      Height          =   3075
      Index           =   2
      Left            =   600
      TabIndex        =   16
      Top             =   4170
      Width           =   10605
      Begin EMS.SmartTextBox txtRecorePos 
         Height          =   315
         Left            =   1575
         TabIndex        =   17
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
         TabIndex        =   18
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
         TabIndex        =   32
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
         TabIndex        =   33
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
         TabIndex        =   34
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
         TabIndex        =   35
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
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   450
         TabIndex        =   19
         Top             =   660
         Width           =   1080
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   855
         TabIndex        =   40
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
         TabIndex        =   39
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
         TabIndex        =   38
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
         TabIndex        =   37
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
         TabIndex        =   36
         Top             =   300
         Width           =   765
      End
   End
   Begin EMS_Control.SmartTab stbMainMenu 
      Height          =   450
      Left            =   0
      TabIndex        =   15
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
End
Attribute VB_Name = "ACCU214_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "ACCU214_3"
Private Const SCREEN_ID  As String = "ACCU214_3"
Private Const TITLE_NAME  As String = "ACCU214_3"

'CREDITOR
   
Private Enum COL_1
   SEND_TREASURY_NO
   PAY_IN_DATE
   PAY_IN_NO
   GF10
   GF13
   GF16
   GF15
   SEND_TREASURY_AMT
   SEND_TRASURY_ID
   count
End Enum

Private Enum COL_2
   RCP_DATE
   RCP_NO
   RCP_DESC
   RCP_AMT
   count
End Enum

Event InvlidPrecondition(ControlName As String)
Private bValidating As Boolean
Private iMode As Enum_ScrMode
Private mCreaditor() As CreditorType
Private mCGridEx1 As CGridEX
Private mClsJournal As clsAccJournal
Private bClearField As Boolean
Private mDocType As String
Private mRbWDId As String
Private mInvID As String
Private mRefDocNo As String
Private mRefDocDate As String
Private mInvNo As String
Private mBudgetYear As String
Private mWDAmt As String
Private mRCode As Long
Private mCreditorId As String
Private mCrtBailId As String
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
Public Property Get wdAmt() As String
   wdAmt = Unformat_Money(txtDifAmt.Text)
End Property
Public Property Get CrtBailId() As String
   CrtBailId = mCrtBailId
End Property
Public Property Get refDocNo() As String

End Property
Public Property Get RefDocDate() As String

End Property
Public Property Set ClsLockUI(val As ClsLockUI)
   Set mLock = val
End Property
Public Property Let budgetYear(val As String)
   mBudgetYear = val
End Property
Public Property Get InvNo() As String
  ' InvNo = txtInvDocNo.Text
End Property

Public Property Get InvId() As String
  ' InvId = txtInvDocNo.tag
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
Public Sub LoadCombo()
On Error GoTo ErrHandle


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCombo")
   err.Raise gErrhandler.LastErrNo, "LoadCombo", gErrhandler.LastErrMsg
End Sub
Private Sub SetUI()
On Error GoTo ErrHandle
   
Dim i As Integer
   Call Set_TabMenu
   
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
   
   txtCrtBailDocNo.TabIndex = i: i = i + 1
   Call SetCtrlProperty(cmdBailDocNO, i)
   Call SetSmartTextBoxProperty(txtDifAmt, i, , eCurrency, 20)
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
   Call stbMainMenu.Click_Tab(0)
   
   Call LoadP2PicCalen(cmdTransDate)
   Call SetCtrlProperty(mskTransDate, i)
   Call SetCtrlProperty(cmdTransDate, i)
   Call SetSmartTextBoxProperty(txtTransGF15, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtTransFoundCode, i, , eNumberOnly, 10)
   Call SetSmartTextBoxProperty(txtTransFoundName, i, , , 150)
   Call SetCtrlProperty(cboTransRecName, i)
   Call SetSmartTextBoxProperty(txtTransRecPos, i, , , 100)
   Call SetSmartTextBoxProperty(txtTransRemark, i, , , 250)
   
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

Private Sub cmdBailDocNO_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS221
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS221
   
   If Not AccValidate_Lengh(mBudgetYear, "ปีงบประมาณ", 4, 4, True) Then
      RaiseEvent InvlidPrecondition("txtBudgetYear")
      GoTo BEFORE_EXIT
   End If
   frm.pRevenueTypeId = mRevenueTypeId
   frm.pBudgetYear = mBudgetYear
   
   Load frm
   frm.Show vbModal
   
   If frm.pCancel Then GoTo BEFORE_EXIT
   
   txtCrtBailDocNo.Text = frm.pCrtBailId
   txtCrtBailDocNo.tag = frm.pCrtBail
   mCrtBailId = frm.pCrtBail
   mCreditorId = frm.pCreditorId
   Call GetData
   
   If txtDifAmt.Enabled And Not txtDifAmt.Locked Then txtDifAmt.SetFocus

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBailDocNO_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetData()
On Error GoTo ErrHandle

    Call A2_GetCreditorBail

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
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
         txtApproveAmt.Text = txtDifAmt.Text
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

Public Function ClearField(Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
   
   Dim ctrl As control
   
   If mRevenueTypeId <> "15" Then
'      txtSendNo.Visible = False
'      txtPayInNo.Visible = False
      txtPayInDate.Visible = False
      txtGF10.Visible = False
      txtGF13.Visible = False
      txtGF16.Visible = False
      txtGF15.Visible = False
'      lblSendNo.Visible = False
      lblSendNo.Caption = "ใบเสร็จรับเงินเลขที่"
'      lblPayInNo.Visible = False
      lblPayInNo = "วันที่ใบเสร็จรับเงิน"
      lblPayInDate.Visible = False
      lblGF10.Visible = False
      lblGF13.Visible = False
      lblGF16.Visible = False
      lblGF15.Visible = False
      lblSendAmt.Caption = "จำนวนเงินที่รับมา"
      lblBgYear.Caption = "ปีงบประมาณที่ได้รับเงิน"
      lblRoDate.Visible = False
      txtRoDate.Visible = False
      lblRecDate.Visible = False
      txtRecDate.Visible = False
   Else
'      txtSendNo.Visible = True
'      txtPayInNo.Visible = True
      txtPayInDate.Visible = True
      txtGF10.Visible = True
      txtGF13.Visible = True
      txtGF16.Visible = True
      txtGF15.Visible = True
'      lblSendNo.Visible = True
      lblSendNo.Caption = "เอกสารนำส่งเงินเลขที่"
'      lblPayInNo.Visible = True
      lblPayInNo = "เลขที่ Pay in"
      lblPayInDate.Visible = True
      lblGF10.Visible = True
      lblGF13.Visible = True
      lblGF16.Visible = True
      lblGF15.Visible = True
      lblSendAmt.Caption = "จำนวนเงินที่นำส่ง"
      lblBgYear.Caption = "ปีงบประมาณที่เงินเข้าคลัง"
      lblRoDate.Visible = True
      txtRoDate.Visible = True
      lblRecDate.Visible = True
      txtRecDate.Visible = True
   End If
   
   If Not bClearField Then GoTo BEFORE_EXIT
   
   For Each ctrl In UserControl.Controls
      If ctrl.name <> cboRecoreName.name And ctrl.name <> txtRecorePos.name And _
         ctrl.name <> cboSignatoryName.name And ctrl.name <> txtSignatoryPos1.name And _
         ctrl.name <> txtSignatoryPos2.name And ctrl.name <> txtSignatoryPos3.name Then
         If ctrl.name <> txtCrtBailDocNo.name Then
            Call ClearControlData(ctrl)
         Else
            If bClearHeader Then
               Call ClearControlData(ctrl)
            End If
         End If
      End If
   Next ctrl
   
   Call SelectApprFlag
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CLearField")
   err.Raise gErrhandler.LastErrNo, "CLearField", gErrhandler.LastErrMsg
End Function

Private Sub txtCrtBailDocNo_Change()
On Error GoTo ErrHandle
   Call ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCrtBailDocNo_Change")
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
   err.Raise gErrhandler.LastErrNo, "UserControl_Initialize", gErrhandler.LastErrMsg
End Sub

Public Sub UnloadControl()
On Error GoTo ErrHandle
   
   Call stbMainMenu.UsrTabTerminate_EX
   Set mCGridEx1 = Nothing
   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadControl")
   err.Raise gErrhandler.LastErrNo, "UnloadControl", gErrhandler.LastErrMsg
End Sub


Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle

   txtCrtBailDocNo.Locked = Not bVal
   cmdBailDocNO.Enabled = bVal
   txtDifAmt.Locked = Not bVal
   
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
         bClearField = True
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
   Dim pData() As String
   Dim name As String
   Dim refDocNo As String
   Dim msg As String
   
   bClearField = False
   If val(gSaSc.SASDGetValue(sout, RET_CODE)) <> RET_OK Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sout, , , False) Then GoTo BEFORE_EXIT
   
   mWdID = SASDGetValue(gSaSc, sout, "WD_ID")
   mWDDocDate = SASDGetValue(gSaSc, sout, "WD_DOC_DATE")
   
   name = gSaSc.SASDGetValue(sout, "CREDITOR_NAME")
   refDocNo = gSaSc.SASDGetValue(sout, "REF_DOC_NO")
   
   If gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO") <> "" Then
      msg = "มีการขอถอนคืนเงินของ " & name & "\nอ้างอิงใบประกาศเลขที่ " & refDocNo & " แล้ว"
      msg = msg & "(เอกสารขอถอนคืนเลขที่ " & gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO") & ")"
      msg = msg & " แล้ว\nต้องการเลือกซ้ำหรือไม่"
      If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) <> vbYes Then
         bClearField = True
         Call ClearField
         GoTo BEFORE_EXIT
      End If
   End If
   
   If gSaSc.SASDGetValue(sout, "WD_ID") <> "" Then mRbWDId = gSaSc.SASDGetValue(sout, "WD_ID")
   txtCreditorName.Text = gSaSc.SASDGetValue(sout, "CREDITOR_NAME")
   txtCreditorAddr.Text = gSaSc.SASDGetValue(sout, "CREDITOR_ADDR")
   mWDDocDate = gSaSc.SASDGetValue(sout, "WD_DOC_DATE")
   txtCrtBailDocNo.Text = gSaSc.SASDGetValue(sout, "BAIL_DOC_NO")
   txtCrtBailDocNo.tag = gSaSc.SASDGetValue(sout, "CRT_BAIL_ID")
   mCrtBailId = gSaSc.SASDGetValue(sout, "CRT_BAIL_ID")
   txtDocDate.Text = ThaiDate(gSaSc.SASDGetValue(sout, "BAIL_DOC_DATE"))
   txtBailType.Text = gSaSc.SASDGetValue(sout, "BAIL_TYPE")
   txtSendAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "SEND_AMT"))
   txtDifAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "WD_AMT"))

   If gSaSc.SASDGetValue(sout, "REC_NAME") <> "" Then
      cboRecoreName.Text = gSaSc.SASDGetValue(sout, "REC_NAME")
      txtRecorePos.Text = gSaSc.SASDGetValue(sout, "REC_POS")
      cboSignatoryName.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_NAME")
      txtSignatoryPos1.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS1")
      txtSignatoryPos2.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS2")
      txtSignatoryPos3.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS3")
   End If

  '====== ADD  NEW ================================================
  txtSendNo.Text = gSaSc.SASDGetValue(sout, "RCP_NO")
  txtPayInNo.Text = ThaiDate(gSaSc.SASDGetValue(sout, "RCP_DATE"))
  txtSendBgYear.Text = gSaSc.SASDGetValue(sout, "JR_BUDGET_YEAR")
  '=================================================================
  
   RowCount = val(gSaSc.SASDGetValue(sout, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, COL_1.count, sout)
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL_1.count) As String
      Call cls.SetValue(i, "RECORD")
      
      txtSendNo.tag = cls.GetValue(i)
      txtSendNo.Text = cls.GetValue(i)
      txtRecDate.Text = ThaiDate(cls.GetValue(i))
      txtPayInDate.Text = ThaiDate(cls.GetValue(i))
      txtRoDate.Text = ThaiDate(cls.GetValue(i))
      txtPayInNo.Text = cls.GetValue(i)
      txtGF10.Text = cls.GetValue(i)
      txtGF13.Text = cls.GetValue(i)
      txtGF16.Text = cls.GetValue(i)
      txtGF15.Text = cls.GetValue(i)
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
   
   '---------------------------------------------------------------------
   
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
   bClearField = True
   
BEFORE_EXIT:
'   mCGridEx1.Rebind
   Set cls = Nothing
   Set cls2 = Nothing
   Exit Function
ErrHandle:
   Set cls = Nothing
   Set cls2 = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "RebineDAta")
   err.Raise gErrhandler.LastErrNo, "RebineDAta", gErrhandler.LastErrMsg
End Function

Private Function A2_GetCreditorBail() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim bailType As String
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim pData() As String
   Dim sSrhOption As String
   
    pSASD = gSaSc.SASDAlloc
   Call mLock.LockFilling

   If mRevenueTypeId = "15" Then
      sSrhOption = "F"
   Else
      sSrhOption = "R"
   End If

   If Not AccValidate_Lengh(txtCrtBailDocNo.Text, "สัญญา / ประกาศเลขที่", 1, 100, True) Then
      mLock.UnlockUI
      txtCrtBailDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", mRbWDId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_NO", txtCrtBailDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CRT_BAIL_ID", mCrtBailId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mCreditorId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSrhOption) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_GetCreditorBail", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "สัญญา / ประกาศเลขที่") Then
      mLock.UnlockUI
      txtCrtBailDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not RebineData(rcode) Then GoTo BEFORE_EXIT
   
   
BEFORE_EXIT:
   Call mLock.UnLockFilling
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call mLock.UnLockFilling
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetCreditorBail")
   err.Raise gErrhandler.LastErrNo, "A2_GetCreditorBail", gErrhandler.LastErrMsg
End Function

Public Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Call mLock.LockFilling
 

   If Not AccValidate_Lengh(txtCrtBailDocNo.Text, "สัญญาเลขที่", 1, 100, True, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      cmdBailDocNO.SetFocus
      GoTo BEFORE_EXIT
   End If
 
   If Not AccValidate_Number(txtDifAmt.Text, "จำนวนเงินที่ขอถอนคืน", True, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtDifAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If StrToDbl(txtDifAmt.Text) <= 0 Then
      Call MsgBox("จำนวนเงินที่ขอถอนคืน  ต้องมีค่ามากกว่า 0 โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtDifAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If StrToDbl(txtDifAmt.Text) > StrToDbl(txtSendAmt.Text) Then
      Call MsgBox("จำนวนเงินที่ขอถอนคืน ต้องไม่เกินจำนวนเงินที่นำส่ง โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtDifAmt.SetFocus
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
   Call mLock.UnLockFilling
   Exit Function
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Public Function AddVarInput(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
   
   i = 0
   If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(txtPayInDate.Text), i) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_NO", txtSendNo.Text, i) Then GoTo BEFORE_EXIT
   
   '========= new =============
   If mRevenueTypeId <> "15" Then
        If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_DATE", DateDMY2YMD(txtPayInNo.Text), i) Then GoTo BEFORE_EXIT
   End If
   '===========================
   
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", 1) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", "1") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSaSc, pSASD, "CRT_BAIL_ID", mCrtBailId, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_ID", txtSendNo.tag, 0) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_NO", txtCrtBailDocNo.Text, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(txtDocDate.Text), 0) Then GoTo BEFORE_EXIT
   
   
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

Public Function Rebine(rcode As Long) As Boolean
On Error GoTo ErrHandle
   
   Call RebineData(rcode)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Rebine")
   err.Raise gErrhandler.LastErrNo, "Rebine", gErrhandler.LastErrMsg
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

Public Function ValidateDataApprove() As Boolean
On Error GoTo ErrHandle

   Dim cls As clsValidateCboOfficer
   
   If Not AccValidate_Lengh(txtApproveDocNo.Text, lblApproveDocNo.Caption, 1, 40, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(txtApproveDocNo)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate.Text, "วันที่บันทึกอนุมัติ /ไม่อนุมัติ", True) Then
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
      GoTo BEFORE_EXIT
   End If
   
   If optY Then
      If Not AccValidate_Number(txtApproveAmt.Text, lblApproveAmt.Caption, True) Then
         mLock.UnlockUI
         Call stbMainMenu.Click_Tab(1)
         Call CtrlSetFocus(txtApproveAmt)
         GoTo BEFORE_EXIT
      End If
      
      If val(txtApproveAmt.Text) > val(txtDifAmt.Text) Then
         MsgBox GetMsg(Invalid_Data, lblApproveAmt.Caption, "ต้องไม่เกิน" & lblDifAmt.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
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


Public Function OnListWarning(ByVal refDocNo As String, ByVal refDocId As String) As Boolean
On Error GoTo ErrHandle

   Call SetMode(Add)
   
   mCrtBailId = refDocId
   txtCrtBailDocNo.Text = refDocNo
   
   Call GetData

   OnListWarning = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnListWarning")
   err.Raise gErrhandler.LastErrNo, "OnListWarning", gErrhandler.LastErrMsg
End Function
