VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.UserControl ACCU214_4 
   BackStyle       =   0  'Transparent
   ClientHeight    =   5595
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11790
   LockControls    =   -1  'True
   ScaleHeight     =   5595
   ScaleWidth      =   11790
   Begin VB.Frame fraTab 
      BackColor       =   &H00C0FFFF&
      ForeColor       =   &H00000000&
      Height          =   4155
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   720
      Width           =   11325
      Begin VB.CommandButton cmdEmpBBName 
         Caption         =   "..."
         Height          =   320
         Left            =   5160
         TabIndex        =   14
         Top             =   240
         Width           =   375
      End
      Begin EMS.SmartTextBox txtEmpPos 
         Height          =   315
         Left            =   2130
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   600
         Width           =   2985
         _ExtentX        =   5265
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
      Begin EMS.SmartTextBox txtSendAmt 
         Height          =   315
         Left            =   2130
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1900
         _ExtentX        =   3360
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
         Left            =   2130
         TabIndex        =   3
         Top             =   1680
         Width           =   1900
         _ExtentX        =   3360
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
      Begin EMS.SmartTextBox txtEmpCardId 
         Height          =   315
         Left            =   2130
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   960
         Width           =   1905
         _ExtentX        =   3360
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
      Begin EMS.SmartTextBox txtEmpBBName 
         Height          =   315
         Left            =   2130
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   240
         Width           =   2985
         _ExtentX        =   5265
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
         Left            =   7485
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   240
         Width           =   3270
         _ExtentX        =   5768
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
         Left            =   7485
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   960
         Width           =   3270
         _ExtentX        =   5768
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
         Left            =   7485
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1100
         _ExtentX        =   1931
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
         Left            =   7485
         TabIndex        =   49
         TabStop         =   0   'False
         Top             =   1680
         Width           =   1100
         _ExtentX        =   1931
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
         Left            =   9660
         TabIndex        =   51
         TabStop         =   0   'False
         Top             =   1680
         Width           =   1100
         _ExtentX        =   1931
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
         Left            =   7485
         TabIndex        =   55
         TabStop         =   0   'False
         Top             =   2040
         Width           =   1100
         _ExtentX        =   1931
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
         Left            =   9660
         TabIndex        =   56
         TabStop         =   0   'False
         Top             =   2040
         Width           =   1100
         _ExtentX        =   1931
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
      Begin EMS.SmartTextBox txtBgYear 
         Height          =   315
         Left            =   7485
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   600
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtRecDate 
         Height          =   315
         Left            =   9660
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   600
         Width           =   1095
         _ExtentX        =   1931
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
      Begin EMS.SmartTextBox txtRoDate 
         Height          =   315
         Left            =   9660
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   1320
         Width           =   1095
         _ExtentX        =   1931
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
      Begin VB.Label lblRoDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ RO"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8970
         TabIndex        =   60
         Top             =   1380
         Width           =   600
      End
      Begin VB.Label lblRecDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เงินเข้าคลัง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8475
         TabIndex        =   61
         Top             =   660
         Width           =   1095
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
         TabIndex        =   62
         Top             =   660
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
         Left            =   8790
         TabIndex        =   18
         Top             =   2100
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
         Left            =   6630
         TabIndex        =   63
         Top             =   2100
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
         Left            =   8790
         TabIndex        =   64
         Top             =   1740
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
         Left            =   6630
         TabIndex        =   50
         Top             =   1740
         Width           =   780
      End
      Begin VB.Label lblPayinDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ Pay in"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6615
         TabIndex        =   48
         Top             =   1380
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
         Left            =   6570
         TabIndex        =   19
         Top             =   1020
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
         Left            =   5895
         TabIndex        =   20
         Top             =   300
         Width           =   1515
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
         Left            =   360
         TabIndex        =   11
         Top             =   1740
         Width           =   1710
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4100
         TabIndex        =   10
         Top             =   1740
         Width           =   285
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขประจำตัวประชาชน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   510
         TabIndex        =   9
         Top             =   1020
         Width           =   1560
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อลูกจ้าง / พนักงานราชการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   1950
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4100
         TabIndex        =   7
         Top             =   1380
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
         Left            =   840
         TabIndex        =   6
         Top             =   1380
         Width           =   1230
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000013&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1470
         TabIndex        =   5
         Top             =   660
         Width           =   600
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
         TabIndex        =   52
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
         TabIndex        =   53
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
         TabIndex        =   54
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
      TabIndex        =   12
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
      BackColor       =   &H008080FF&
      Height          =   3075
      Index           =   2
      Left            =   750
      TabIndex        =   21
      Top             =   2370
      Width           =   10605
      Begin EMS.SmartTextBox txtRecorePos 
         Height          =   315
         Left            =   1575
         TabIndex        =   79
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
         TabIndex        =   80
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
         TabIndex        =   81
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
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่งผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   450
         TabIndex        =   40
         Top             =   660
         Width           =   1080
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อผู้จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   855
         TabIndex        =   39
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
         TabIndex        =   38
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
         TabIndex        =   37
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
         TabIndex        =   36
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
         TabIndex        =   35
         Top             =   300
         Width           =   765
      End
   End
   Begin VB.Label Label24 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H80000013&
      BackStyle       =   0  'Transparent
      Caption         =   "เอกสารนำส่งเงินเลขที่"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   0
      TabIndex        =   65
      Top             =   0
      Width           =   1515
   End
   Begin VB.Label Label12 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H80000013&
      BackStyle       =   0  'Transparent
      Caption         =   "เอกสารนำส่งเงินเลขที่"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   0
      TabIndex        =   82
      Top             =   0
      Width           =   1515
   End
End
Attribute VB_Name = "ACCU214_4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "ACCU214_4"
Private Const SCREEN_ID  As String = "ACCU214_4"
Private Const TITLE_NAME  As String = "ACCU214_4"

Private Type Emp_Type
   bbId As String
   cardId As String
   titleName As String
   firstName As String
   lastName As String
   posName As String
   fullname As String
End Type
   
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
Private iMode As Enum_ScrMode
Private mClsJournal As clsAccJournal
Private mEmp() As Emp_Type
Private bClearField As Boolean
Private mDocType As String
Private mRbWDId As String
Private mInvID As String
Private mRefDocNo As String
Private mRefDocDate As String
Private mInvNo As String
Private mBudgetYear As String
Private mCrtBailId As String
Private mEmpBailId As String
Private mEmpBailAmt As String
Private mWDAmt As String
Private mRCode As Long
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
Public Property Get EmpBailId() As String
   EmpBailId = mEmpBailId
End Property
Public Property Get CrtBailId() As String
   CrtBailId = mCrtBailId
End Property
Public Property Get wdAmt() As String
   wdAmt = Unformat_Money(txtDifAmt.Text)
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
   
   Call SetCtrlProperty(cmdEmpBBName, i)
   Call SetSmartTextBoxProperty(txtDifAmt, i, , eCurrency)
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

Private Function A2_GetEmployeeBail() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim sData As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData() As String
   Dim sSrhOption As String
   
   If mRevenueTypeId = "16" Then
      sSrhOption = "F"
   Else
      sSrhOption = "R"
   End If

    pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_ID", mRbWDId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_ID", mEmpBailId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSrhOption) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_GetEmployeeBail", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Call RebineData(rcode)
   
   A2_GetEmployeeBail = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_GetEmployeeBail")
   err.Raise gErrhandler.LastErrNo, "A2_GetEmployeeBail", gErrhandler.LastErrMsg
End Function


Private Sub GetData()
On Error GoTo ErrHandle
   Call A2_GetEmployeeBail
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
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

Private Sub cmdEmpBBName_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS248
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS248
   
   If Not AccValidate_Lengh(mBudgetYear, "ปีงบประมาณ", 4, 4, True) Then
      RaiseEvent InvlidPrecondition("txtBudgetYear")
      GoTo BEFORE_EXIT
   End If
   
   frm.pBudgetYear = mBudgetYear
   frm.pRevenueTypeId = mRevenueTypeId
   Load frm
   frm.Show vbModal
   If frm.pCancel Then GoTo BEFORE_EXIT
   mEmpBailId = frm.pEmpBailId
   Call GetData
   
   If txtDifAmt.Enabled And Not txtDifAmt.Locked Then txtDifAmt.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEmpBBName_Click")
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
   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnloadControl")
   err.Raise gErrhandler.LastErrNo, "UnloadControl", gErrhandler.LastErrMsg
End Sub



Private Sub EnableControl(bVal As Boolean)
On Error GoTo ErrHandle

   cmdEmpBBName.Enabled = bVal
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

Public Function AddVarInput(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
   
   i = 0
   If Not SASDAddVar_Array(gSaSc, pSASD, "PAY_IN_DATE", DateDMY2YMD(txtPayInDate.Text), i) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_NO", txtSendNo.Text, i) Then GoTo BEFORE_EXIT
   
   '========= new =============
   If mRevenueTypeId <> "16" Then
        If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_DATE", DateDMY2YMD(txtPayInNo.Text), i) Then GoTo BEFORE_EXIT
   End If
   '===========================
   
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", "1") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", "1") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar_Array(gSaSc, pSASD, "EMP_BAIL_ID", mEmpBailId, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_NO", txtEmpBBName.Text, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REF_DOC_DATE", gCurrentDate, 0) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_ID", txtSendNo.tag, 0) Then GoTo BEFORE_EXIT
   
   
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
   
   
   If Not AccValidate_Lengh(txtEmpBBName.Text, "ชื่อลูกจ้าง / พนักงานราชการ", 1, 100, True) Then
      mLock.UnlockUI
      cmdEmpBBName.SetFocus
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
      
   If val(UnFormat_Number(txtDifAmt.Text)) > val(UnFormat_Number(txtSendAmt.Text)) Then
      Call MsgBox("จำนวนเงินที่ขอถอนคืน ต้องไม่เกินจำนวนเงินที่นำส่ง โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(0)
      txtDifAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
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
   
   If mRevenueTypeId <> "16" Then
      txtPayInDate.Visible = False
      txtGF10.Visible = False
      txtGF13.Visible = False
      txtGF16.Visible = False
      txtGF15.Visible = False
      txtRoDate.Visible = False
      txtPayInNo.Visible = False
      lblPayInDate.Visible = False
      lblGF10.Visible = False
      lblGF13.Visible = False
      lblGF16.Visible = False
      lblGF15.Visible = False
      lblRoDate.Visible = False
      lblPayInNo.Visible = False
      lblSendAmt.Caption = "จำนวนเงินที่รับมา"
      lblSendNo.Caption = "ใบเสร็จรับเงินเลขที่"
      lblBgYear.Caption = "ปีงบประมาณที่รับเงิน"
      lblRecDate.Caption = "วันที่ใบเสร็จรับเงิน"
      
   Else
      txtPayInDate.Visible = True
      txtGF10.Visible = True
      txtGF13.Visible = True
      txtGF16.Visible = True
      txtGF15.Visible = True
      txtRoDate.Visible = True
      txtPayInNo.Visible = True
      lblPayInDate.Visible = True
      lblGF10.Visible = True
      lblGF13.Visible = True
      lblGF16.Visible = True
      lblGF15.Visible = True
      lblRoDate.Visible = True
      lblPayInNo.Visible = True
      lblSendAmt.Caption = "จำนวนเงินที่นำส่ง"
      lblSendNo.Caption = "เอกสารนำส่งเงินเลขที่"
      lblBgYear.Caption = "ปีงบประมาณที่เงินเข้าคลัง"
      lblRecDate.Caption = "วันที่เงินเข้าคลัง"
      
   End If

   If Not bClearField Then
      GoTo BEFORE_EXIT
   End If
      
   For Each ctrl In UserControl.Controls
      If ctrl.name <> cboRecoreName.name And ctrl.name <> txtRecorePos.name And _
         ctrl.name <> cboSignatoryName.name And ctrl.name <> txtSignatoryPos1.name And _
         ctrl.name <> txtSignatoryPos2.name And ctrl.name <> txtSignatoryPos3.name Then
         If ctrl.name <> txtEmpBBName.name Then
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
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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
   Dim cls2 As clsPipeData
   Dim pData() As String
   Dim msg As String
   Dim fullname As String
   
   
   bClearField = False
   If val(gSaSc.SASDGetValue(sout, RET_CODE)) <> RET_OK Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sout, , , False) Then GoTo BEFORE_EXIT
   
   mWdID = SASDGetValue(gSaSc, sout, "WD_ID")
   mWDDocDate = SASDGetValue(gSaSc, sout, "WD_DOC_DATE")
   
   fullname = gSaSc.SASDGetValue(sout, "EMP_NAME")
   If gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO") <> "" Then
      msg = "ลูกจ้าง / พนักงานราชการ\n" & fullname & ""
      msg = msg & "\nมีการนำไปใช้อ้างอิงในการจัดทำเอกสารขอถอนคืนเงินเลขที่ "
      msg = msg & gSaSc.SASDGetValue(sout, "DUP_WD_DOC_NO")
      msg = msg & " แล้ว\nต้องการเลือกซ้ำหรือไม่"
      If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) <> vbYes Then
         bClearField = True
         Call ClearField
         GoTo BEFORE_EXIT
      End If
   End If
   
   If gSaSc.SASDGetValue(sout, "BUDGET_YEAR") <> "" Then mBudgetYear = gSaSc.SASDGetValue(sout, "BUDGET_YEAR")
   txtEmpCardId.Text = Format_CardID(gSaSc.SASDGetValue(sout, "CARD_ID"))
   mEmpBailId = gSaSc.SASDGetValue(sout, "EMP_BAIL_ID")
   mEmpBailAmt = gSaSc.SASDGetValue(sout, "EMP_AMT")
   txtEmpBBName.Text = fullname
   mWDDocDate = gSaSc.SASDGetValue(sout, "WD_DOC_DATE")
   txtEmpPos.Text = gSaSc.SASDGetValue(sout, "POS_NAME")
   txtSendAmt.Text = Format_Money(gSaSc.SASDGetValue(sout, "SEND_AMT"))
   txtDifAmt.Text = Format_Number(gSaSc.SASDGetValue(sout, "WD_AMT"))
   
   If gSaSc.SASDGetValue(sout, "REC_NAME") <> "" Then
      cboRecoreName.Text = gSaSc.SASDGetValue(sout, "REC_NAME")
      txtRecorePos.Text = gSaSc.SASDGetValue(sout, "REC_POS")
      cboSignatoryName.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_NAME")
      txtSignatoryPos1.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS1")
      txtSignatoryPos2.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS2")
      txtSignatoryPos3.Text = gSaSc.SASDGetValue(sout, "SIGNATORY_POS3")
   End If
   
'   ========== add new ===============
   If mRevenueTypeId <> "16" Then
        txtSendNo.Text = gSaSc.SASDGetValue(sout, "RCP_NO")
        txtPayInNo.Text = ThaiDate(gSaSc.SASDGetValue(sout, "RCP_DATE"))
   End If
'  ==================================
   
   txtBgYear.Text = gSaSc.SASDGetValue(sout, "JR_BUDGET_YEAR")
   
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
   
   RowCount = val(gSaSc.SASDGetValue(sout, "TAB_2_RC"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL_1.count, sout) Then GoTo BEFORE_EXIT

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
    
   RebineData = True
   
BEFORE_EXIT:
   bClearField = True
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RebineData")
   err.Raise gErrhandler.LastErrNo, "RebineData", gErrhandler.LastErrMsg
End Function

Public Function Rebine(rcode As Long) As Boolean
On Error GoTo ErrHandle
   If Not RebineData(rcode) Then GoTo BEFORE_EXIT
   Rebine = True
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
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRemark.Text, "หมายเหตุ", 1, 250, False) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(1)
      Call CtrlSetFocus(txtRemark)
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
