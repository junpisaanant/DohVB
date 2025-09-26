VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS263 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8580
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12075
   LinkTopic       =   "Form1"
   ScaleHeight     =   8580
   ScaleWidth      =   12075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   121
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8950
      TabIndex        =   120
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame FrameTab 
      BackColor       =   &H00E8EFE0&
      Height          =   2835
      Index           =   2
      Left            =   4770
      TabIndex        =   107
      Top             =   180
      Width           =   8595
      Begin VB.CheckBox chkCopyForCon 
         BackColor       =   &H00E8EFE0&
         Caption         =   "ใช้ที่อยู่เดียวกับใบเสร็จ"
         Height          =   285
         Left            =   2640
         TabIndex        =   37
         Top             =   180
         Width           =   1980
      End
      Begin VB.ComboBox cboConPrv 
         Height          =   315
         Left            =   2655
         TabIndex        =   44
         Top             =   1935
         Width           =   1905
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   315
         Left            =   2655
         TabIndex        =   38
         Top             =   495
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   17
         Mask            =   "#-####-#####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtConMobile 
         Height          =   315
         Left            =   2655
         TabIndex        =   47
         Top             =   2295
         Width           =   1905
         _ExtentX        =   3360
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
      Begin EMS.SmartTextBox txtConLastName 
         Height          =   315
         Left            =   7425
         TabIndex        =   41
         Top             =   855
         Width           =   3030
         _ExtentX        =   5345
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConTitleName 
         Height          =   315
         Left            =   2655
         TabIndex        =   39
         Top             =   855
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   15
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
      Begin EMS.SmartTextBox txtConFirstName 
         Height          =   315
         Left            =   3900
         TabIndex        =   40
         Top             =   855
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConFax 
         Height          =   315
         Left            =   5730
         TabIndex        =   48
         Top             =   2295
         Width           =   1905
         _ExtentX        =   3360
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
      Begin EMS.SmartTextBox txtConPostcode 
         Height          =   315
         Left            =   5730
         TabIndex        =   45
         Top             =   1920
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtConTel 
         Height          =   315
         Left            =   8610
         TabIndex        =   46
         Top             =   1935
         Width           =   1840
         _ExtentX        =   3254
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
      Begin EMS.SmartTextBox txtConAddr2 
         Height          =   315
         Left            =   2655
         TabIndex        =   43
         Top             =   1575
         Width           =   7800
         _ExtentX        =   13758
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConAddr1 
         Height          =   315
         Left            =   2655
         TabIndex        =   42
         Top             =   1215
         Width           =   7800
         _ExtentX        =   13758
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtConEmail 
         Height          =   315
         Left            =   8610
         TabIndex        =   49
         Top             =   2295
         Width           =   1840
         _ExtentX        =   3254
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
      Begin VB.Label lblConCardID 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "หมายเลขบัตรประจำตัวประชาชน"
         Height          =   195
         Left            =   330
         TabIndex        =   119
         Top             =   530
         Width           =   2250
      End
      Begin VB.Label lblConLastName 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "สกุล"
         Height          =   195
         Left            =   7020
         TabIndex        =   118
         Top             =   900
         Width           =   645
      End
      Begin VB.Label lblConFirstName 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ชื่อ"
         Height          =   195
         Left            =   3615
         TabIndex        =   117
         Top             =   900
         Width           =   675
      End
      Begin VB.Label lblConTitleName 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "คำนำหน้า"
         Height          =   195
         Left            =   1900
         TabIndex        =   116
         Top             =   900
         Width           =   675
      End
      Begin VB.Label lblConMobile 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรศัพท์เคลื่อนที่"
         Height          =   195
         Left            =   1365
         TabIndex        =   115
         Top             =   2330
         Width           =   1200
      End
      Begin VB.Label lblConFax 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรสาร"
         Height          =   195
         Left            =   5145
         TabIndex        =   114
         Top             =   2330
         Width           =   525
      End
      Begin VB.Label lblConPostcode 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "รหัสไปรษณีย์"
         Height          =   195
         Left            =   4740
         TabIndex        =   113
         Top             =   1970
         Width           =   930
      End
      Begin VB.Label lblConTel 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "โทรศัพท์"
         Height          =   195
         Left            =   7935
         TabIndex        =   112
         Top             =   1970
         Width           =   615
      End
      Begin VB.Label lblConPrv 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "จังหวัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2100
         TabIndex        =   111
         Top             =   1970
         Width           =   465
      End
      Begin VB.Label lblConAddr2 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 2"
         Height          =   195
         Left            =   1530
         TabIndex        =   110
         Top             =   1610
         Width           =   1035
      End
      Begin VB.Label lblConAddr1 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "ที่อยู่บรรทัดที่ 1"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1545
         TabIndex        =   109
         Top             =   1260
         Width           =   1020
      End
      Begin VB.Label lblConEmail 
         AutoSize        =   -1  'True
         BackColor       =   &H00E8EFE0&
         Caption         =   "อีเมล์"
         Height          =   195
         Left            =   8190
         TabIndex        =   108
         Top             =   2330
         Width           =   360
      End
   End
   Begin VB.Frame FrameType 
      BackColor       =   &H00FFFFFF&
      Height          =   2235
      Index           =   1
      Left            =   8220
      TabIndex        =   67
      Top             =   2520
      Width           =   8400
      Begin VB.CheckBox chkJurStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   255
         Left            =   1800
         TabIndex        =   14
         Top             =   1820
         Width           =   855
      End
      Begin EMS.SmartTextBox txtJurTaxID 
         Height          =   315
         Left            =   6960
         TabIndex        =   10
         Top             =   360
         Width           =   2295
         _ExtentX        =   4048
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
      Begin EMS.SmartTextBox txtJurRemark 
         Height          =   315
         Left            =   1800
         TabIndex        =   13
         Top             =   1440
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtJurWebsite 
         Height          =   315
         Left            =   1800
         TabIndex        =   12
         Top             =   1080
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtJurName 
         Height          =   315
         Left            =   1800
         TabIndex        =   11
         Top             =   720
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtJurCode 
         Height          =   315
         Left            =   1800
         TabIndex        =   9
         Top             =   360
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblJurTaxID 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขประจำตัวเสียภาษี"
         Height          =   195
         Left            =   5400
         TabIndex        =   73
         Top             =   400
         Width           =   1455
      End
      Begin VB.Label lblJurCode 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1080
         TabIndex        =   72
         Top             =   400
         Width           =   645
      End
      Begin VB.Label lblJurName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อนิติบุคคล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   900
         TabIndex        =   71
         Top             =   760
         Width           =   825
      End
      Begin VB.Label lblJurWebsite 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "Web Site"
         Height          =   195
         Left            =   1065
         TabIndex        =   70
         Top             =   1120
         Width           =   660
      End
      Begin VB.Label lblJurRemark 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   1050
         TabIndex        =   69
         Top             =   1480
         Width           =   675
      End
      Begin VB.Label lblJurStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1260
         TabIndex        =   68
         Top             =   1820
         Width           =   465
      End
   End
   Begin VB.Frame FrameType 
      BackColor       =   &H00FFFFFF&
      Height          =   2400
      Index           =   2
      Left            =   750
      TabIndex        =   81
      Top             =   270
      Width           =   9015
      Begin VB.CheckBox chkPersonStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   255
         Left            =   2280
         TabIndex        =   23
         Top             =   2040
         Width           =   855
      End
      Begin EMS.SmartTextBox txtPersonLastName 
         Height          =   315
         Left            =   6375
         TabIndex        =   20
         Top             =   960
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPersonTaxID 
         Height          =   315
         Left            =   6360
         TabIndex        =   16
         Top             =   240
         Width           =   2535
         _ExtentX        =   4471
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
      Begin EMS.SmartTextBox txtPersonMobile 
         Height          =   315
         Left            =   2280
         TabIndex        =   21
         Top             =   1320
         Width           =   2280
         _ExtentX        =   4022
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
      Begin EMS.SmartTextBox txtPersonTitleName 
         Height          =   315
         Left            =   2280
         TabIndex        =   18
         Top             =   960
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   15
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
      Begin EMS.SmartTextBox txtPersonCode 
         Height          =   315
         Left            =   2280
         TabIndex        =   15
         Top             =   240
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPersonFirstName 
         Height          =   315
         Left            =   3480
         TabIndex        =   19
         Top             =   960
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPersonRemark 
         Height          =   315
         Left            =   2280
         TabIndex        =   22
         Top             =   1680
         Width           =   6645
         _ExtentX        =   11721
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox MaskEdBox2 
         Height          =   315
         Left            =   2280
         TabIndex        =   17
         Top             =   600
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   17
         Mask            =   "#-####-#####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblPersonTaxID 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขประจำตัวเสียภาษี"
         Height          =   195
         Left            =   4800
         TabIndex        =   90
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label lblPersonCode 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1605
         TabIndex        =   89
         Top             =   240
         Width           =   645
      End
      Begin VB.Label lblPersonCardID 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขบัตรประชาชน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   600
         TabIndex        =   88
         Top             =   600
         Width           =   1620
      End
      Begin VB.Label lblPersonTitleName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "คำนำหน้า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1575
         TabIndex        =   87
         Top             =   960
         Width           =   675
      End
      Begin VB.Label lblPersonMobile 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "โทรศัพท์เคลื่อนที่"
         Height          =   195
         Left            =   1050
         TabIndex        =   86
         Top             =   1320
         Width           =   1200
      End
      Begin VB.Label lblPersonStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1785
         TabIndex        =   85
         Top             =   2040
         Width           =   465
      End
      Begin VB.Label lblPersonFirstName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3240
         TabIndex        =   84
         Top             =   960
         Width           =   675
      End
      Begin VB.Label lblPersonLastName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สกุล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5970
         TabIndex        =   83
         Top             =   960
         Width           =   645
      End
      Begin VB.Label lblPersonRemark 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   1575
         TabIndex        =   82
         Top             =   1680
         Width           =   675
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5490
      TabIndex        =   55
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "นำเข้าไฟล์"
      Height          =   375
      Left            =   6885
      TabIndex        =   56
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4125
      TabIndex        =   54
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   53
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   52
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   51
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   57
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2385
         Index           =   1
         Left            =   990
         TabIndex        =   100
         Top             =   3510
         Width           =   8715
         Begin VB.CheckBox chkCopyForDoc 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ใช้ที่อยู่เดียวกับใบเสร็จ"
            Height          =   285
            Left            =   1980
            TabIndex        =   30
            Top             =   225
            Width           =   1950
         End
         Begin VB.ComboBox cboDocPrv 
            Height          =   315
            Left            =   1980
            TabIndex        =   33
            Top             =   1305
            Width           =   1905
         End
         Begin EMS.SmartTextBox txtDocFax 
            Height          =   315
            Left            =   1980
            TabIndex        =   36
            Top             =   1665
            Width           =   1500
            _ExtentX        =   2646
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
         Begin EMS.SmartTextBox txtDocPostcode 
            Height          =   315
            Left            =   5220
            TabIndex        =   34
            Top             =   1305
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtDocTel 
            Height          =   315
            Left            =   7830
            TabIndex        =   35
            Top             =   1305
            Width           =   1545
            _ExtentX        =   2725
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
         Begin EMS.SmartTextBox txtDocAddr2 
            Height          =   315
            Left            =   1980
            TabIndex        =   32
            Top             =   945
            Width           =   7395
            _ExtentX        =   13044
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtDocAddr1 
            Height          =   315
            Left            =   1980
            TabIndex        =   31
            Top             =   585
            Width           =   7395
            _ExtentX        =   13044
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblDocAddr1 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ที่อยู่บรรทัดที่ 1"
            Height          =   195
            Left            =   900
            TabIndex        =   106
            Top             =   620
            Width           =   1020
         End
         Begin VB.Label lblDocAddr2 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ที่อยู่บรรทัดที่ 2"
            Height          =   195
            Left            =   885
            TabIndex        =   105
            Top             =   980
            Width           =   1035
         End
         Begin VB.Label lblDocPrv 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จังหวัด"
            Height          =   195
            Left            =   1455
            TabIndex        =   104
            Top             =   1350
            Width           =   465
         End
         Begin VB.Label lblDocTel 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "โทรศัพท์"
            Height          =   195
            Left            =   7110
            TabIndex        =   103
            Top             =   1350
            Width           =   615
         End
         Begin VB.Label lblDocPostcode 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสไปรษณีย์"
            Height          =   195
            Left            =   4230
            TabIndex        =   102
            Top             =   1350
            Width           =   930
         End
         Begin VB.Label lblDocFax 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   1395
            TabIndex        =   101
            Top             =   1700
            Width           =   525
         End
      End
      Begin VB.Frame FrameType 
         BackColor       =   &H00FFFFFF&
         Height          =   3135
         Index           =   0
         Left            =   510
         TabIndex        =   59
         Top             =   90
         Width           =   9975
         Begin VB.ComboBox cboOrgOtherType 
            Height          =   315
            Left            =   6960
            TabIndex        =   5
            Top             =   720
            Width           =   2330
         End
         Begin VB.CheckBox chkOrgOtherStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   1800
            TabIndex        =   8
            Top             =   1820
            Width           =   855
         End
         Begin EMS.SmartTextBox txtOrgOtherTaxID 
            Height          =   315
            Left            =   6960
            TabIndex        =   3
            Top             =   360
            Width           =   2295
            _ExtentX        =   4048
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
         Begin EMS.SmartTextBox txtOrgOtherRemark 
            Height          =   315
            Left            =   1800
            TabIndex        =   7
            Top             =   1440
            Width           =   7455
            _ExtentX        =   13150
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
         Begin EMS.SmartTextBox txtOrgOtherWebsite 
            Height          =   315
            Left            =   1800
            TabIndex        =   6
            Top             =   1080
            Width           =   7455
            _ExtentX        =   13150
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
         Begin EMS.SmartTextBox txtOrgOtherName 
            Height          =   315
            Left            =   1800
            TabIndex        =   4
            Top             =   720
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtOrgOtherCode 
            Height          =   315
            Left            =   1800
            TabIndex        =   2
            Top             =   360
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblOrgOtherType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5610
            TabIndex        =   66
            Top             =   760
            Width           =   1245
         End
         Begin VB.Label lblOrgOtherTaxID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขประจำตัวเสียภาษี"
            Height          =   195
            Left            =   5400
            TabIndex        =   65
            Top             =   400
            Width           =   1455
         End
         Begin VB.Label lblOrgOtherCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสผู้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1080
            TabIndex        =   64
            Top             =   400
            Width           =   645
         End
         Begin VB.Label lblOrgOtherName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อหน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   63
            Top             =   760
            Width           =   885
         End
         Begin VB.Label lblOrgOtherWebsite 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "Web Site"
            Height          =   195
            Left            =   1065
            TabIndex        =   62
            Top             =   1120
            Width           =   660
         End
         Begin VB.Label lblOrgOtherRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   1050
            TabIndex        =   61
            Top             =   1480
            Width           =   675
         End
         Begin VB.Label lblOrgOtherStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1260
            TabIndex        =   60
            Top             =   1820
            Width           =   465
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2265
         Index           =   0
         Left            =   360
         TabIndex        =   74
         Top             =   3120
         Width           =   7845
         Begin EMS.SmartTextBox txtReceiptFax 
            Height          =   315
            Left            =   1980
            TabIndex        =   29
            Top             =   1665
            Width           =   1500
            _ExtentX        =   2646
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
         Begin EMS.SmartTextBox txtReceiptPostcode 
            Height          =   315
            Left            =   5220
            TabIndex        =   27
            Top             =   1305
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtReceiptTel 
            Height          =   315
            Left            =   7830
            TabIndex        =   28
            Top             =   1305
            Width           =   1545
            _ExtentX        =   2725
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
         Begin VB.ComboBox cboReceiptPrv 
            Height          =   315
            Left            =   1980
            TabIndex        =   26
            Top             =   1305
            Width           =   1905
         End
         Begin EMS.SmartTextBox txtReceiptAddr2 
            Height          =   315
            Left            =   1980
            TabIndex        =   25
            Top             =   945
            Width           =   7395
            _ExtentX        =   13044
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtReceiptAddr1 
            Height          =   315
            Left            =   1980
            TabIndex        =   24
            Top             =   585
            Width           =   7395
            _ExtentX        =   13044
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblReceiptFax 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   1395
            TabIndex        =   80
            Top             =   1700
            Width           =   525
         End
         Begin VB.Label lblReceiptPostcode 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสไปรษณีย์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4230
            TabIndex        =   79
            Top             =   1350
            Width           =   930
         End
         Begin VB.Label lblReceiptTel 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "โทรศัพท์"
            Height          =   195
            Left            =   7110
            TabIndex        =   78
            Top             =   1350
            Width           =   615
         End
         Begin VB.Label lblReceiptPrv 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จังหวัด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1455
            TabIndex        =   77
            Top             =   1350
            Width           =   465
         End
         Begin VB.Label lblReceiptAddr2 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ที่อยู่บรรทัดที่ 2"
            Height          =   195
            Left            =   885
            TabIndex        =   76
            Top             =   980
            Width           =   1035
         End
         Begin VB.Label lblReceiptAddr1 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ที่อยู่บรรทัดที่ 1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   900
            TabIndex        =   75
            Top             =   620
            Width           =   1020
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   315
         TabIndex        =   91
         Top             =   6210
         Width           =   11055
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   92
            TabStop         =   0   'False
            Top             =   45
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3540
            TabIndex        =   93
            TabStop         =   0   'False
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   94
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9180
            TabIndex        =   95
            TabStop         =   0   'False
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   99
            Top             =   45
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   98
            Top             =   45
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8220
            TabIndex        =   97
            Top             =   45
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   96
            Top             =   45
            Width           =   735
         End
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   495
         Left            =   240
         TabIndex        =   58
         Top             =   3120
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   873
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
      Begin VB.ComboBox cboRenterType 
         Height          =   315
         Left            =   1560
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   3315
      End
      Begin VB.Label lblRenterType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "ประเภทผู้เช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   600
         TabIndex        =   50
         Top             =   240
         Width           =   915
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmEMSS263"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS263"
Private Const SCREEN_ID = "EMSS263"
Private Const TITLE_NAME = "ข้อมูลทะเบียนผู้เช่านอกกรมทางหลวง"

Private Const MENU_NAME_0 = "ที่อยู่ตามใบเสร็จ"
Private Const MENU_NAME_1 = "ที่อยู่สำหรับจัดส่งเอกสาร"
Private Const MENU_NAME_2 = "ผู้ติดต่อ"

Private Const CONST_FLAG_TYPE_1 As String = "1"
Private Const CONST_FLAG_TYPE_2 As String = "2"
Private Const CONST_CHECK As String = "1"
Private Const CONST_UNCHECK As String = "0"
Private Const CONST_SERVICE_OPTION_1 As String = "1"
Private Const CONST_SERVICE_OPTION_2 As String = "2"

Private mArrRenterType() As String
Private mArrRenterOrgType() As String
Private mReceiptPrv() As String
Private mDocPrv() As String
Private mConPrv() As String

Private mRenterTypeCount As Long
Private mRenterOrgTypeCount As Long
Private mReceiptPrvCount As Long
Private mDocPrvCount As Long
Private mConPrvCount As Long

Private mRenterID As String
Private mRenterCode As String
Private mRenterName As String
Private mRenterTypeCode As String
Private mStatus As String
Private mJurStatus As String
Private mPersonStatus As String
Private mOrgTypeCodeTmp As String
Private mReceiptPrvID As String
Private mReceiptPrvName As String
Private mDocPrvID As String
Private mDocPrvName As String
Private mConPrvID As String
Private mConPrvName As String
Private mFlagValidate As String

Private mSCREEN_NO As String
Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private iModeTmp As Enum_ScrMode
Private Const FilterPic = "CSV (*.csv)|*.csv"

'================================== Sub Program ==================================

Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub


Private Sub initCombo()
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long

   If Not modCombo.LoadDataCboProvince(cboReceiptPrv, mReceiptPrv(), True, mReceiptPrvCount) Then GoTo BEFORE_EXIT
   
   Erase mDocPrv
   Erase mConPrv
   cboDocPrv.Clear
   cboConPrv.Clear
      
   ReDim mDocPrv(UBound(mReceiptPrv), 3) As String
   ReDim mConPrv(UBound(mReceiptPrv), 3) As String
   
   For i = 0 To UBound(mReceiptPrv)
      
      For j = 0 To 3
         mDocPrv(i, j) = mReceiptPrv(i, j)
         mConPrv(i, j) = mReceiptPrv(i, j)
      Next j
      cboDocPrv.AddItem (cboReceiptPrv.List(i))
      cboConPrv.AddItem (cboReceiptPrv.List(i))
   Next i
'   If Not modCombo.LoadDataCboProvince(cboDocPrv, mDocPrv(), True, mDocPrvCount) Then GoTo BEFORE_EXIT
'   If Not modCombo.LoadDataCboProvince(cboConPrv, mConPrv(), True, mConPrvCount) Then GoTo BEFORE_EXIT
    
   If Not modCombo.LoadDataCboRenterType(cboRenterType, mArrRenterType, False, False, mRenterTypeCount) Then GoTo BEFORE_EXIT
   
   ' ขาด Combo ประเภทหน่วยงาน
   If Not modCombo.LoadDataCboRenterOrgType(cboOrgOtherType, mArrRenterOrgType(), True, mRenterOrgTypeCount) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   Err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub setTab()
On Error GoTo ErrHandle

  stbMainMenu.DrawImage
  Dim i As Integer
  For i = 0 To 2
   FrameTab(i).Left = 225
   FrameTab(i).top = 3500
   FrameTab(i).Width = 11220
   FrameTab(i).Height = 2715
  Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
End Sub

Private Sub cboConPrv_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call RenderField(CONST_FLAG_TYPE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboConPrv_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocPrv_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call RenderField(CONST_FLAG_TYPE_1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDocPrv_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOrgOtherType_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call RenderField(CONST_FLAG_TYPE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboConPrv_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCopyForCon_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call RenderField(CONST_FLAG_TYPE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCopyForCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCopyForDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call RenderField(CONST_FLAG_TYPE_1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCopyForDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   iModeTmp = Add
   Call SetMode(Me, iMode)
   'Call SetButtonDetail
   'Call SetButton(iMode)

   Call ClearField
   
   Call SetButtonDetail
   
   chkOrgOtherStatus.value = Checked
   mStatus = ACTIVE_CODE
   
   chkJurStatus.value = Checked
   mJurStatus = ACTIVE_CODE
   
   chkPersonStatus.value = Checked
   mPersonStatus = ACTIVE_CODE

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
      iMode = initial
      cboRenterType.Enabled = False
      Call ClearField
      Call SetButtonDetail
   Else
      GetData
      iMode = Ready
   End If

   

  
   mLock.UnlockUI
   'cmdAdd.SetFocus
   Call SetMode(Me, iMode)
   Call SetButtonDetail
   
   
   'Call SetButton(iMode)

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdDelete_Click
   
'   If Not List_Renter() Then
'      'ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
'   End If
   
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
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetMode(Me, iMode)

   Call SetButtonDetail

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

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ไฟล์นำเข้าอัตราค่าเช่า"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowOpen

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As Object
Dim pVSP As SVSP
Dim pSuccess As Boolean
   PrintReport = False
   Load frmPreview
   Set clsReport = New clsRptEMSS263
   Set pVSP = frmPreview.mSVSP
   clsReport.LET_VSP = pVSP
   
   clsReport.RENTER_TYPE_CODE = mRenterTypeCode
   clsReport.RENTER_TYPE_NAME = cboRenterType.Text
   If mRenterTypeCode = gRenterType.Other_Gov_Renter Then
      clsReport.RENTER_CODE = txtOrgOtherCode.Text
      clsReport.RENTER_TAX_ID = txtOrgOtherTaxID.Text
      clsReport.RENTER_FIRST_NAME = txtOrgOtherName.Text
      clsReport.RENTER_ORG_TYPE_NAME = cboOrgOtherType.Text
      clsReport.RENTER_WEBSITE = txtOrgOtherWebsite.Text
      clsReport.RENTER_REMARK = txtOrgOtherRemark.Text
      clsReport.RENTER_STATUS = mStatus
      
   ElseIf mRenterTypeCode = gRenterType.Jur_Renter Then
         clsReport.RENTER_CODE = txtJurCode.Text
         clsReport.RENTER_TAX_ID = txtJurTaxID.Text
         clsReport.RENTER_FIRST_NAME = txtJurName.Text
         clsReport.RENTER_WEBSITE = txtJurWebsite.Text
         clsReport.RENTER_REMARK = txtJurRemark.Text
         clsReport.RENTER_STATUS = mStatus
   
   Else
         clsReport.RENTER_CODE = txtPersonCode.Text
         clsReport.RENTER_TAX_ID = txtPersonTaxID.Text
         clsReport.RENTER_CARD_ID = MaskEdBox2.Text
         clsReport.RENTER_TITLE_NAME = txtPersonTitleName.Text
         clsReport.RENTER_FIRST_NAME = txtPersonFirstName.Text
         clsReport.RENTER_LAST_NAME = txtPersonLastName.Text
         clsReport.RENTER_MOBILE = txtPersonMobile.Text
         clsReport.RENTER_REMARK = txtPersonRemark.Text
         clsReport.RENTER_STATUS = mStatus
   End If
   
   
   ' - - - Tab 1 - - -
   clsReport.RECEIPT_ADDR1 = txtReceiptAddr1.Text
   clsReport.RECEIPT_ADDR2 = txtReceiptAddr2.Text
   clsReport.RECEIPT_PRV_NAME = cboReceiptPrv.Text
   clsReport.RECEIPT_POSTCODE = txtReceiptPostcode.Text
   clsReport.RECEIPT_TEL = txtReceiptTel.Text
   clsReport.RECEIPT_FAX = txtReceiptFax.Text
   
   ' - - - Tab 2 - - -
   clsReport.DOC_ADDR1 = txtDocAddr1.Text
   clsReport.DOC_ADDR2 = txtDocAddr2.Text
   clsReport.DOC_PRV_NAME = cboDocPrv.Text
   clsReport.DOC_POSTCODE = txtDocPostcode.Text
   clsReport.DOC_TEL = txtDocTel.Text
   clsReport.DOC_FAX = txtDocFax.Text
   
   ' - - - Tab 3 - - -
   clsReport.CON_CARD_ID = IIf(MaskEdBox1.Text = ClearMskEd(MaskEdBox1), "", MaskEdBox1.Text)
   clsReport.CON_TITLE_NAME = txtConTitleName.Text
   clsReport.CON_FIRST_NAME = txtConFirstName.Text
   clsReport.CON_LAST_NAME = txtConLastName.Text
   clsReport.CON_ADDR1 = txtConAddr1.Text
   clsReport.CON_ADDR2 = txtConAddr2.Text
   clsReport.CON_PRV_NAME = cboConPrv.Text
   clsReport.CON_POSTCODE = txtConPostcode.Text
   clsReport.CON_TEL = txtConTel.Text
   clsReport.CON_FAX = txtConFax.Text
   clsReport.CON_MOBILE = txtConMobile.Text
   clsReport.CON_FAX = txtConFax.Text
   clsReport.CON_EMAIL = txtConEmail.Text
   
'   If chkToFile.value Then
'      frmPreview.mSVSP.SaveFile = True
'      frmPreview.mSVSP.fileName = Trim$(txtToFile.Text)
'      Call frmPreview.mSVSP.OpenSaveFile
'   Else
'      frmPreview.mSVSP.SaveFile = False
'   End If
   
   pSuccess = clsReport.PrintReport
   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function


Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
'      iMode = Initial
'      Call SetMode(Me, iMode)
'      Call ClearField
'      Call SetButtonDetail
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButtonDetail
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButtonDetail
   End If
   

   Call GetData
   Call ManageCombo
   
   iMode = Ready
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   Dim frm As frmEMSS263_1
   Set frm = New frmEMSS263_1
   frm.ShowAllOrg = False
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mRenterID = frm.gRENTER_ID
      mRenterCode = frm.gRENTER_CODE
      mRenterName = frm.gRENTER_NAME
      mRenterTypeCode = frm.gRENTER_TYPE_CODE
      mStatus = frm.gStatus
   End If
   
   Unload frm
   
   If Not frm.SelectCancel Then
      Dim pTmp1 As String
      For i = 0 To mRenterTypeCount
         pTmp1 = mArrRenterType(i, 0)
         If mRenterTypeCode = pTmp1 Then
            cboRenterType.listindex = i
            Call cboRenterType_Click
            Exit For
         End If
      Next i
      
      Call GetData
      Call ManageCombo
      
      iMode = Ready
      Call SetMode(Me, iMode)
   End If
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================================================================

Private Sub ManageCombo()
On Error GoTo ErrHandle
Dim i As Long
Dim pTmp1 As String

   If Trim$(cboOrgOtherType.Text) <> "" Then
      For i = 0 To mRenterOrgTypeCount
         pTmp1 = mArrRenterOrgType(i, 0)
         If mOrgTypeCodeTmp = pTmp1 Then
            cboOrgOtherType.listindex = i
            Exit For
         End If
      Next i
   End If
   
   If Trim$(cboReceiptPrv.Text) <> "" Then
      For i = 0 To mReceiptPrvCount
         pTmp1 = mReceiptPrv(i, 0)
         If mReceiptPrvID = pTmp1 Then
            cboReceiptPrv.listindex = i
            Exit For
         End If
      Next i
   End If

   If Trim$(cboDocPrv.Text) <> "" Then
      For i = 0 To mDocPrvCount
         pTmp1 = mDocPrv(i, 0)
         If mDocPrvID = pTmp1 Then
            cboDocPrv.listindex = i
            Exit For
         End If
      Next i
   End If

   If Trim$(cboConPrv.Text) <> "" Then
      For i = 0 To mConPrvCount
         pTmp1 = mConPrv(i, 0)
         If mConPrvID = pTmp1 Then
            cboConPrv.listindex = i
            Exit For
         End If
      Next i
   End If

BEFORE_EXIT:
    Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ManageCombo")
   Err.Raise gErrhandler.LastErrNo, "ManageCombo", gErrhandler.LastErrMsg
End Sub



'===================================== Event =====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim i As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
  ' cmdDoc_no.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdImport.tag = "EXPORT"
   mFlagValidate = True
   
   iMode = initial
   Call SetMode(Me, iMode)
   cmdImport.Visible = False
   Call InitForm_Style(Me, True, True)
   Call Set_TabMenu
   Call stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   
   Call initCombo
   
   cboRenterType.listindex = 0
   cboRenterType.Enabled = False
   Call SetButtonDetail
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call setTab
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS263 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub cboRenterType_Click()
Select Case cboRenterType.listindex
      Case 0
         FrameType(2).Visible = False
         FrameType(1).Visible = False
         FrameType(0).Visible = True
      Case 1
         FrameType(2).Visible = False
         FrameType(0).Visible = False
         FrameType(1).Visible = True
      Case 2
         FrameType(0).Visible = False
         FrameType(1).Visible = False
         FrameType(2).Visible = True
   End Select

   FrameType(cboRenterType.listindex).top = 585
   FrameType(cboRenterType.listindex).Left = 270
   FrameType(cboRenterType.listindex).Width = 11175
   FrameType(cboRenterType.listindex).Height = 2415
End Sub


Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If

   For iX = 0 To 2
      FrameTab(iX).Visible = CBool(iX = Index)
   Next
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

   InsertData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSASc, "E2_InsRenterOut", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   mRenterID = gSASc.SASDGetValue(rcode, "RENTER_ID")
   
   mRenterTypeCode = ""
   mRenterCode = ""
   mStatus = ""

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function


Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_UpdRenterOut", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function


Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long

   GetData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   'If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CONST_SERVICE_OPTION_1) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "RENTER_TYPE", mRenterTypeCode) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", mRenterCode) Then
      GoTo BEFORE_EXIT
   End If

      If Not SASDAddVar(gSASc, pSASD, "STATUS", mStatus) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, "E2_GetRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
      
   mRenterID = gSASc.SASDGetValue(rcode, "RENTER_ID")
   mRenterCode = gSASc.SASDGetValue(rcode, "RENTER_CODE")
   mRenterTypeCode = gSASc.SASDGetValue(rcode, "RENTER_TYPE")
   
   ' Combo = Other Government
   If mRenterTypeCode = gRenterType.Other_Gov_Renter Then
      txtOrgOtherCode.Text = gSASc.SASDGetValue(rcode, "RENTER_CODE")
      txtOrgOtherTaxID.Text = gSASc.SASDGetValue(rcode, "RENTER_TAX_ID")
      txtOrgOtherName.Text = gSASc.SASDGetValue(rcode, "RENTER_FIRST_NAME")
      mOrgTypeCodeTmp = gSASc.SASDGetValue(rcode, "RENTER_ORG_TYPE_CODE")
      cboOrgOtherType.Text = gSASc.SASDGetValue(rcode, "RENTER_ORG_TYPE_NAME")
      txtOrgOtherWebsite.Text = gSASc.SASDGetValue(rcode, "RENTER_WEBSITE")
      txtOrgOtherRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
      mStatus = gSASc.SASDGetValue(rcode, "STATUS")
      If mStatus = ACTIVE_CODE Then
         chkOrgOtherStatus.value = Checked
      Else
         chkOrgOtherStatus.value = Unchecked
      End If
      
   ' Combo = Juristic
   ElseIf mRenterTypeCode = gRenterType.Jur_Renter Then
      txtJurCode.Text = gSASc.SASDGetValue(rcode, "RENTER_CODE")
      txtJurTaxID.Text = gSASc.SASDGetValue(rcode, "RENTER_TAX_ID")
      txtJurName.Text = gSASc.SASDGetValue(rcode, "RENTER_FIRST_NAME")
      txtJurWebsite.Text = gSASc.SASDGetValue(rcode, "RENTER_WEBSITE")
      txtJurRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
      mStatus = gSASc.SASDGetValue(rcode, "STATUS")
      If mStatus = ACTIVE_CODE Then
         chkJurStatus.value = Checked
      Else
         chkJurStatus.value = Unchecked
      End If
   
   ' Combo = Person
   Else
      Dim pCardID As String
      txtPersonCode.Text = gSASc.SASDGetValue(rcode, "RENTER_CODE")
      txtPersonTaxID.Text = gSASc.SASDGetValue(rcode, "RENTER_TAX_ID")
      pCardID = gSASc.SASDGetValue(rcode, "RENTER_CARD_ID")
      MaskEdBox2.Text = FormatCardId(pCardID)
      txtPersonTitleName.Text = gSASc.SASDGetValue(rcode, "RENTER_TITLE_NAME")
      txtPersonFirstName.Text = gSASc.SASDGetValue(rcode, "RENTER_FIRST_NAME")
      txtPersonLastName.Text = gSASc.SASDGetValue(rcode, "RENTER_LAST_NAME")
      txtPersonMobile.Text = gSASc.SASDGetValue(rcode, "RENTER_MOBILE")
      txtPersonRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
      mStatus = gSASc.SASDGetValue(rcode, "STATUS")
      If mStatus = ACTIVE_CODE Then
         chkPersonStatus.value = Checked
      Else
         chkPersonStatus.value = Unchecked
      End If
   
   End If
   
   ' - - - Tab 1 - - -
   txtReceiptAddr1.Text = gSASc.SASDGetValue(rcode, "RECEIPT_ADDR1")
   txtReceiptAddr2.Text = gSASc.SASDGetValue(rcode, "RECEIPT_ADDR2")
   mReceiptPrvID = gSASc.SASDGetValue(rcode, "RECEIPT_PRV_ID")
   cboReceiptPrv.Text = gSASc.SASDGetValue(rcode, "RECEIPT_PRV_NAME")
   txtReceiptPostcode.Text = gSASc.SASDGetValue(rcode, "RECEIPT_POSTCODE")
   txtReceiptTel.Text = gSASc.SASDGetValue(rcode, "RECEIPT_TEL")
   txtReceiptFax.Text = gSASc.SASDGetValue(rcode, "RECEIPT_FAX")

   ' - - - Tab 2 - - -
   txtDocAddr1.Text = gSASc.SASDGetValue(rcode, "DOC_ADDR1")
   txtDocAddr2.Text = gSASc.SASDGetValue(rcode, "DOC_ADDR2")
   mDocPrvID = gSASc.SASDGetValue(rcode, "DOC_PRV_ID")
   cboDocPrv.Text = gSASc.SASDGetValue(rcode, "DOC_PRV_NAME")
   txtDocPostcode.Text = gSASc.SASDGetValue(rcode, "DOC_POSTCODE")
   txtDocTel.Text = gSASc.SASDGetValue(rcode, "DOC_TEL")
   txtDocFax.Text = gSASc.SASDGetValue(rcode, "DOC_FAX")
      
   ' - - - Tab 3 - - -
   Dim sConCardIdTmp As String
   sConCardIdTmp = gSASc.SASDGetValue(rcode, "CON_CARD_ID")
   If sConCardIdTmp <> "" Then
      MaskEdBox1.Text = FormatCardId(sConCardIdTmp)
   Else
      MaskEdBox1.Text = gConstCardIDFormat
   End If
   
   'MaskEdBox1.Text = gSASc.SASDGetValue(rcode, "CON_CARD_ID")
   txtConTitleName.Text = gSASc.SASDGetValue(rcode, "CON_TITLE_NAME")
   txtConFirstName.Text = gSASc.SASDGetValue(rcode, "CON_FIRST_NAME")
   txtConLastName.Text = gSASc.SASDGetValue(rcode, "CON_LAST_NAME")
   txtConAddr1.Text = gSASc.SASDGetValue(rcode, "CON_ADDR1")
   txtConAddr2.Text = gSASc.SASDGetValue(rcode, "CON_ADDR2")
      
   mConPrvID = gSASc.SASDGetValue(rcode, "CON_PRV_ID")
   cboConPrv.Text = gSASc.SASDGetValue(rcode, "CON_PRV_NAME")
   txtConPostcode.Text = gSASc.SASDGetValue(rcode, "CON_POSTCODE")
   txtConTel.Text = gSASc.SASDGetValue(rcode, "CON_TEL")
   txtConMobile.Text = gSASc.SASDGetValue(rcode, "CON_MOBILE")
   txtConFax.Text = gSASc.SASDGetValue(rcode, "CON_FAX")
   txtConEmail.Text = gSASc.SASDGetValue(rcode, "CON_EMAIL")

   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))

   'For i = 0 To RowCount - 1
      'If gSASc.SASDGetValue(rcode, "EN_TYPE_CODE" & "[" & i & "]") = "6" Then
         
'         pData(CONST_SEQ_NUMBER) = i + 1
'         pData(CONST_DRV_POS_CODE) = gSASc.SASDGetValue(rcode, "DRV_POS_CODE" & "[" & i & "]")
'         pData(CONST_DRV_POS_NAME) = gSASc.SASDGetValue(rcode, "DRV_POS_NAME" & "[" & i & "]")
'         pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
'         'pData(CONST_STATUS) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
'         pTmp1 = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
'         If pTmp1 = ACTIVE_CODE Then
'            pData(CONST_STATUS) = ACTIVE_NAME
'         Else
'            pData(CONST_STATUS) = CANCEL_NAME
'         End If
'         pData(CONST_STATUS_TMP) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
'
'         pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
'         pData(CONST_CREATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
'         pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
'         pData(CONST_UPDATE_DATE) = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
'
'
'         mCArray.Add pData
      'End If
   'Next i
   
   'Call Message Show Add Data Complete
   'Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function



Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      'mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = initial
   'Call SetButton(iMode)
   Call SetMode(Me, iMode)
   Call SetButtonDetail
   Call ClearField
   'mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

'Dim sRATE_DRV_ID As String: Dim sEFF_DATE As String

DeleteData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_DelRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function


'=================================================================================

'==================================== Button =====================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================================================================

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle

Dim sRenterTypeCodeTmp As String

Dim sFormat As String
Dim sProvince As String
Dim sRenterOrgCenter As String
Dim i As Long

   Validate_Data = False
   
   sRenterTypeCodeTmp = Trim$(mArrRenterType(cboRenterType.listindex, 0))
   
   
   ' - - - Validate Area Combo Other Goverment - - -
   If sRenterTypeCodeTmp = gRenterType.Other_Gov_Renter Then
      If Trim$(txtOrgOtherCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblOrgOtherCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtOrgOtherCode.Enabled Then txtOrgOtherCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtOrgOtherCode.Text)) < 5 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblOrgOtherCode.Caption, "ต้องรหัสต้องมีครบ 5 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtOrgOtherCode.Enabled Then txtOrgOtherCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Trim$(txtOrgOtherName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblOrgOtherName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtOrgOtherName.Enabled Then txtOrgOtherName.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Trim$(cboOrgOtherType.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblOrgOtherType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If cboOrgOtherType.Enabled Then cboOrgOtherType.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      ' - - - Validate Area Combo Jurister - - -
   ElseIf sRenterTypeCodeTmp = gRenterType.Jur_Renter Then
      If Trim$(txtJurCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblJurCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtJurCode.Enabled Then txtJurCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Len(Trim$(txtJurCode.Text)) < 5 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblJurCode.Caption, "ต้องรหัสต้องมีครบ 5 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtJurCode.Enabled Then txtJurCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Trim$(txtJurName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblJurName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtJurName.Enabled Then txtJurName.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   
   ' - - - Validate Area Combo Other Person - - -
   Else
      If Trim$(txtPersonCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPersonCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtPersonCode.Enabled Then txtPersonCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtPersonCode.Text)) < 5 Then
         Call GetResMsg(0, GetMsg(No_Data_Match, lblPersonCode.Caption, "ต้องรหัสต้องมีครบ 5 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtPersonCode.Enabled Then txtPersonCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(MaskEdBox2.Text) = gConstCardIDMask Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPersonCardID.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If MaskEdBox2.Enabled Then MaskEdBox2.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtPersonTitleName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPersonTitleName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtPersonTitleName.Enabled Then txtPersonTitleName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtPersonFirstName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPersonFirstName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtPersonFirstName.Enabled Then txtPersonFirstName.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtPersonLastName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblPersonLastName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtPersonLastName.Enabled Then txtPersonLastName.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   
  ' - - - Vaildate Data In Tab 1  - - -
   If Trim$(txtReceiptAddr1.Text) = "" Then
      Set mLock = New clsLockUI
      Call mLock.init(Me)
      Call stbMainMenu_Click(0)
      stbMainMenu.Selected(0) = True
      Call GetResMsg(0, GetMsg(Missing_Data, lblReceiptAddr1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReceiptAddr1.Enabled Then txtReceiptAddr1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboReceiptPrv.Text) = "" Then
      Set mLock = New clsLockUI
      Call mLock.init(Me)
      mFlagValidate = False
      Call stbMainMenu_Click(0)
      stbMainMenu.Selected(0) = True
      Call GetResMsg(0, GetMsg(Invalid_Data, lblReceiptPrv.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboReceiptPrv.Enabled Then cboReceiptPrv.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboReceiptPrv.Text <> "" Then
      cboReceiptPrv.listindex = GetListIndexByText(cboReceiptPrv)
      If cboReceiptPrv.listindex < 0 Then
         Set mLock = New clsLockUI
         Call mLock.init(Me)
         mFlagValidate = False
         Call stbMainMenu_Click(0)
         stbMainMenu.Selected(0) = True
         Call GetResMsg(0, GetMsg(Invalid_Data, lblReceiptPrv.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         If cboReceiptPrv.Enabled Then cboReceiptPrv.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtReceiptPostcode.Text) = "" Then
      Set mLock = New clsLockUI
      Call mLock.init(Me)
      mFlagValidate = False
      Call stbMainMenu_Click(0)
      stbMainMenu.Selected(0) = True
      Call GetResMsg(0, GetMsg(Invalid_Data, lblReceiptPostcode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReceiptPostcode.Enabled Then txtReceiptPostcode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDocPrv.Text <> "" Then
         cboDocPrv.listindex = GetListIndexByText(cboDocPrv)
         If cboDocPrv.listindex < 0 Then
         Set mLock = New clsLockUI
         Call mLock.init(Me)
         mFlagValidate = False
         Call stbMainMenu_Click(1)
         stbMainMenu.Selected(1) = True
         Call GetResMsg(0, GetMsg(Missing_Data, lblDocPrv.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         If cboDocPrv.Enabled Then cboDocPrv.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboConPrv.Text <> "" Then
      cboConPrv.listindex = GetListIndexByText(cboConPrv)
      If cboConPrv.listindex < 0 Then
         Set mLock = New clsLockUI
         Call mLock.init(Me)
         mFlagValidate = False
         Call stbMainMenu_Click(2)
         stbMainMenu.Selected(2) = True
         Call GetResMsg(0, GetMsg(Missing_Data, lblConPrv.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         If cboConPrv.Enabled Then cboConPrv.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim k As Long
Dim i As Long

Dim sRENTER_TYPE_CODE As String
Dim sRENTER_ORG_TYPE_CODE As String
Dim sRENTER_STATUS As String
Dim sRENTER_CARD_ID As String
Dim sRECEIPT_PRV_ID As String
Dim sDOC_PRV_ID As String
Dim sCON_PRV_ID As String
Dim sCON_CARD_ID As String

   Input_InsVarData = False

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   sRENTER_TYPE_CODE = ""
   sRENTER_ORG_TYPE_CODE = ""
   sRENTER_STATUS = ""
   sRENTER_CARD_ID = ""
   sRECEIPT_PRV_ID = ""
   sDOC_PRV_ID = ""
   sCON_PRV_ID = ""
   
   If iMode = edit Then
      If Not SASDAddVar(gSASc, pSASD, "RENTER_ID", mRenterID) Then
         GoTo BEFORE_EXIT
      End If
   End If

   sRENTER_TYPE_CODE = Trim$(mArrRenterType(cboRenterType.listindex, 0))
   If Not SASDAddVar(gSASc, pSASD, "RENTER_TYPE", sRENTER_TYPE_CODE) Then
      GoTo BEFORE_EXIT
   End If

   ' - - - Other Goverment - - -
   If sRENTER_TYPE_CODE = gRenterType.Other_Gov_Renter Then

      If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", Trim$(txtOrgOtherCode.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID", Trim$(txtOrgOtherTaxID.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_FIRST_NAME", Trim$(txtOrgOtherName.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      ' Hard Code ไว้ก่อน รอจนกว่า Combo OrgType เสร็จ
      If iMode = Add Then
         sRENTER_ORG_TYPE_CODE = Trim$(mArrRenterOrgType(cboOrgOtherType.listindex, 0))
      Else
         sRENTER_ORG_TYPE_CODE = Trim$(mOrgTypeCodeTmp)
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_ORG_TYPE_CODE", sRENTER_ORG_TYPE_CODE) Then
      'If Not SASDAddVar(gSASc, pSASD, "RENTER_ORG_TYPE_CODE", "AA") Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_WEBSITE", Trim$(txtOrgOtherWebsite.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtOrgOtherRemark.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If chkOrgOtherStatus.value = Checked Then
         sRENTER_STATUS = ACTIVE_CODE
      Else
         sRENTER_STATUS = CANCEL_CODE
      End If
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sRENTER_STATUS) Then
         GoTo BEFORE_EXIT
      End If
   
   ' - - - Juristic - - -
   ElseIf sRENTER_TYPE_CODE = gRenterType.Jur_Renter Then
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", Trim$(txtJurCode.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID", Trim$(txtJurTaxID.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_FIRST_NAME", Trim$(txtJurName.Text)) Then
         GoTo BEFORE_EXIT
      End If

      If Not SASDAddVar(gSASc, pSASD, "RENTER_WEBSITE", Trim$(txtJurWebsite.Text)) Then
         GoTo BEFORE_EXIT
      End If

      If Not SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtJurRemark.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If chkJurStatus.value = Checked Then
         sRENTER_STATUS = ACTIVE_CODE
      Else
         sRENTER_STATUS = CANCEL_CODE
      End If
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sRENTER_STATUS) Then
         GoTo BEFORE_EXIT
      End If
      
   ' - - - Person - - -
   Else
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_CODE", Trim$(txtPersonCode.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID", Trim$(txtPersonTaxID.Text)) Then
         GoTo BEFORE_EXIT
      End If

      sRENTER_CARD_ID = Replace(MaskEdBox2.Text, "-", "")
      If Not SASDAddVar(gSASc, pSASD, "RENTER_CARD_ID", Trim$(sRENTER_CARD_ID)) Then
         GoTo BEFORE_EXIT
      End If

      If Not SASDAddVar(gSASc, pSASD, "RENTER_TITLE_NAME", Trim$(txtPersonTitleName.Text)) Then
         GoTo BEFORE_EXIT
      End If

      If Not SASDAddVar(gSASc, pSASD, "RENTER_FIRST_NAME", Trim$(txtPersonFirstName.Text)) Then
         GoTo BEFORE_EXIT
      End If

      If Not SASDAddVar(gSASc, pSASD, "RENTER_LAST_NAME", Trim$(txtPersonLastName.Text)) Then
         GoTo BEFORE_EXIT
      End If

      If Not SASDAddVar(gSASc, pSASD, "RENTER_MOBILE", Trim$(txtPersonMobile.Text)) Then
         GoTo BEFORE_EXIT
      End If

      If Not SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtPersonRemark.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      If chkPersonStatus.value = Checked Then
         sRENTER_STATUS = ACTIVE_CODE
      Else
         sRENTER_STATUS = CANCEL_CODE
      End If
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sRENTER_STATUS) Then
         GoTo BEFORE_EXIT
      End If
      
   End If
   

   ' - - - Tab 1 - - -
   
   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_ADDR1", Trim$(txtReceiptAddr1.Text)) Then
         GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_ADDR2", Trim$(txtReceiptAddr2.Text)) Then
         GoTo BEFORE_EXIT
   End If
   
   cboReceiptPrv.listindex = GetListIndexByText(cboReceiptPrv)
   If cboReceiptPrv.listindex >= 0 Then
      sRECEIPT_PRV_ID = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 0))
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_PRV_ID", sRECEIPT_PRV_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_POSTCODE", Trim$(txtReceiptPostcode.Text)) Then
         GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_TEL", Trim$(txtReceiptTel.Text)) Then
         GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "RECEIPT_FAX", Trim$(txtReceiptFax.Text)) Then
         GoTo BEFORE_EXIT
   End If


   ' - - - Tab 2 - - -

   If Not SASDAddVar(gSASc, pSASD, "DOC_ADDR1", Trim$(txtDocAddr1.Text)) Then
         GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_ADDR2", Trim$(txtDocAddr2.Text)) Then
         GoTo BEFORE_EXIT
   End If
   
   cboDocPrv.listindex = GetListIndexByText(cboDocPrv)
   If cboDocPrv.listindex >= 0 Then
      sDOC_PRV_ID = Trim$(mDocPrv(cboDocPrv.listindex, 0))
   End If

   If Not SASDAddVar(gSASc, pSASD, "DOC_PRV_ID", sDOC_PRV_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "DOC_POSTCODE", Trim$(txtDocPostcode.Text)) Then
         GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "DOC_TEL", Trim$(txtDocTel.Text)) Then
         GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "DOC_FAX", Trim$(txtDocFax.Text)) Then
         GoTo BEFORE_EXIT
   End If

' - - - Tab 3 - - -
   If MaskEdBox1.Text <> gConstCardIDFormat Then
      sCON_CARD_ID = Replace(MaskEdBox1.Text, "-", "")
   Else
      sCON_CARD_ID = ""
   End If
   If Not SASDAddVar(gSASc, pSASD, "CON_CARD_ID", sCON_CARD_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_TITLE_NAME", Trim$(txtConTitleName.Text)) Then
      GoTo BEFORE_EXIT
   End If


   If Not SASDAddVar(gSASc, pSASD, "CON_FIRST_NAME", Trim$(txtConFirstName.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_LAST_NAME", txtConLastName.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_ADDR1", txtConAddr1.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_ADDR2", txtConAddr2.Text) Then
        GoTo BEFORE_EXIT
   End If

   cboConPrv.listindex = GetListIndexByText(cboConPrv)
   If cboConPrv.listindex >= 0 Then
      sCON_PRV_ID = Trim$(mConPrv(cboConPrv.listindex, 0))
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_PRV_ID", sCON_PRV_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "CON_POSTCODE", txtConPostcode.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_TEL", txtConTel.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_FAX", txtConFax.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_MOBILE", txtConMobile.Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "CON_EMAIL", txtConEmail.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function

Private Sub RenderField(FlagType As Integer)
On Error GoTo ErrHandle
Dim s_RECEIPT_PRV_ID As String
Dim s_RECEIPT_PRV_NAME As String

s_RECEIPT_PRV_ID = ""
s_RECEIPT_PRV_NAME = ""

If FlagType = 1 Then
   If chkCopyForDoc.value = CONST_CHECK Then
      txtDocAddr1.Text = txtReceiptAddr1.Text
      txtDocAddr2.Text = txtReceiptAddr2.Text
      
      If cboReceiptPrv.Text <> "" Then
         cboReceiptPrv.listindex = GetListIndexByText(cboReceiptPrv)
         If cboReceiptPrv.listindex >= 0 Then
            s_RECEIPT_PRV_ID = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 0))
            s_RECEIPT_PRV_NAME = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 3))
         Else
            s_RECEIPT_PRV_ID = -1
            s_RECEIPT_PRV_NAME = ""
         End If
      End If
      mDocPrvID = s_RECEIPT_PRV_ID
      mDocPrvName = s_RECEIPT_PRV_NAME
      cboDocPrv.Text = s_RECEIPT_PRV_NAME
      
      txtDocPostcode.Text = txtReceiptPostcode.Text
      txtDocTel.Text = txtReceiptTel.Text
      txtDocFax.Text = txtReceiptFax.Text
   End If
ElseIf FlagType = 2 Then
   If chkCopyForCon.value = CONST_CHECK Then
      txtConAddr1.Text = txtReceiptAddr1.Text
      txtConAddr2.Text = txtReceiptAddr2.Text
      
      If cboReceiptPrv.Text <> "" Then
         s_RECEIPT_PRV_ID = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 0))
         s_RECEIPT_PRV_NAME = Trim$(mReceiptPrv(cboReceiptPrv.listindex, 3))
      End If
      mConPrvID = s_RECEIPT_PRV_ID
      mConPrvName = s_RECEIPT_PRV_NAME
      cboConPrv.Text = s_RECEIPT_PRV_NAME
      
      txtConPostcode.Text = txtReceiptPostcode.Text
      txtConTel.Text = txtReceiptTel.Text
      txtConFax.Text = txtReceiptFax.Text
   End If
End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderField")
   Err.Raise gErrhandler.LastErrNo, "RenderField", gErrhandler.LastErrMsg
End Sub

Private Sub SetButtonDetail()
On Error GoTo ErrHandle
Dim obj As control
            
'Me.Enabled = True

If iMode = Add Then
' Combo RenterType = Other Government
   cboRenterType.Enabled = True
   cboOrgOtherType.Enabled = True
   txtOrgOtherCode.Enabled = True
   txtOrgOtherTaxID.Enabled = True
   txtOrgOtherName.Enabled = True
   txtOrgOtherWebsite.Enabled = True
   txtOrgOtherRemark.Enabled = True
   chkOrgOtherStatus.Enabled = True

' Combo RenterType = Juristic
   txtJurCode.Enabled = True
   txtJurTaxID.Enabled = True
   txtJurName.Enabled = True
   txtJurWebsite.Enabled = True
   txtJurRemark.Enabled = True
   chkJurStatus.Enabled = True

   ' Combo RenterType = Person
   txtPersonCode.Enabled = True
   txtPersonTaxID.Enabled = True
   MaskEdBox2.Enabled = True
   txtPersonTitleName.Enabled = True
   txtPersonFirstName.Enabled = True
   txtPersonLastName.Enabled = True
   txtPersonMobile.Enabled = True
   txtPersonRemark.Enabled = True
   chkPersonStatus.Enabled = True

' Tab1
   txtReceiptAddr1.Enabled = True
   txtReceiptAddr2.Enabled = True
   cboReceiptPrv.Enabled = True
   txtReceiptPostcode.Enabled = True
   txtReceiptTel.Enabled = True
   txtReceiptFax.Enabled = True

' Tab2
   chkCopyForDoc.Enabled = True
   txtDocAddr1.Enabled = True
   txtDocAddr2.Enabled = True
   cboDocPrv.Enabled = True
   txtDocPostcode.Enabled = True
   txtDocTel.Enabled = True
   txtDocFax.Enabled = True

'Tab3
   chkCopyForCon.Enabled = True
   MaskEdBox1.Enabled = True
   txtConTitleName.Enabled = True
   txtConFirstName.Enabled = True
   txtConLastName.Enabled = True
   txtConAddr1.Enabled = True
   txtConAddr2.Enabled = True
   cboConPrv.Enabled = True
   txtConPostcode.Enabled = True
   txtConTel.Enabled = True
   txtConFax.Enabled = True
   txtConMobile.Enabled = True
   txtConEmail.Enabled = True

   
ElseIf iMode = edit Then
   
' Combo RenterType = Other Government
   cboRenterType.Enabled = False
   cboOrgOtherType.Enabled = True
   txtOrgOtherCode.Enabled = True
   txtOrgOtherTaxID.Enabled = True
   txtOrgOtherName.Enabled = True
   txtOrgOtherWebsite.Enabled = True
   txtOrgOtherRemark.Enabled = True
   chkOrgOtherStatus.Enabled = True

' Combo RenterType = Juristic
   txtJurCode.Enabled = True
   txtJurTaxID.Enabled = True
   txtJurName.Enabled = True
   txtJurWebsite.Enabled = True
   txtJurRemark.Enabled = True
   chkJurStatus.Enabled = True

' Combo RenterType = Person
txtPersonCode.Enabled = True
txtPersonTaxID.Enabled = True
MaskEdBox2.Enabled = True
txtPersonTitleName.Enabled = True
txtPersonFirstName.Enabled = True
txtPersonLastName.Enabled = True
txtPersonMobile.Enabled = True
txtPersonRemark.Enabled = True
chkPersonStatus.Enabled = True

' Tab1
   txtReceiptAddr1.Enabled = True
   txtReceiptAddr2.Enabled = True
   cboReceiptPrv.Enabled = True
   txtReceiptPostcode.Enabled = True
   txtReceiptTel.Enabled = True
   txtReceiptFax.Enabled = True

' Tab2
   chkCopyForDoc.Enabled = True
   txtDocAddr1.Enabled = True
   txtDocAddr2.Enabled = True
   cboDocPrv.Enabled = True
   txtDocPostcode.Enabled = True
   txtDocTel.Enabled = True
   txtDocFax.Enabled = True

'Tab3
   chkCopyForCon.Enabled = True
   MaskEdBox1.Enabled = True
   txtConTitleName.Enabled = True
   txtConFirstName.Enabled = True
   txtConLastName.Enabled = True
   txtConAddr1.Enabled = True
   txtConAddr2.Enabled = True
   cboConPrv.Enabled = True
   txtConPostcode.Enabled = True
   txtConTel.Enabled = True
   txtConFax.Enabled = True
   txtConMobile.Enabled = True
   txtConEmail.Enabled = True
   
Else

' Combo RenterType = Other Government
   cboRenterType.Enabled = False
   txtOrgOtherCode.Enabled = False
   txtOrgOtherTaxID.Enabled = False
   cboOrgOtherType.Enabled = False
   txtOrgOtherName.Enabled = False
   txtOrgOtherWebsite.Enabled = False
   txtOrgOtherRemark.Enabled = False
   chkOrgOtherStatus.Enabled = False

' Combo RenterType = Juristic
   txtJurCode.Enabled = False
   txtJurTaxID.Enabled = False
   txtJurName.Enabled = False
   txtJurWebsite.Enabled = False
   txtJurRemark.Enabled = False
   chkJurStatus.Enabled = False

   ' Combo RenterType = Person
   txtPersonCode.Enabled = False
   txtPersonTaxID.Enabled = False
   MaskEdBox2.Enabled = False
   txtPersonTitleName.Enabled = False
   txtPersonFirstName.Enabled = False
   txtPersonLastName.Enabled = False
   txtPersonMobile.Enabled = False
   txtPersonRemark.Enabled = False
   chkPersonStatus.Enabled = False


' Tab1
   txtReceiptAddr1.Enabled = False
   txtReceiptAddr2.Enabled = False
   cboReceiptPrv.Enabled = False
   txtReceiptPostcode.Enabled = False
   txtReceiptTel.Enabled = False
   txtReceiptFax.Enabled = False

' Tab2
   chkCopyForDoc.Enabled = False
   txtDocAddr1.Enabled = False
   txtDocAddr2.Enabled = False
   cboDocPrv.Enabled = False
   txtDocPostcode.Enabled = False
   txtDocTel.Enabled = False
   txtDocFax.Enabled = False

'Tab3
   chkCopyForCon.Enabled = False
   MaskEdBox1.Enabled = False
   txtConTitleName.Enabled = False
   txtConFirstName.Enabled = False
   txtConLastName.Enabled = False
   txtConAddr1.Enabled = False
   txtConAddr2.Enabled = False
   cboConPrv.Enabled = False
   txtConPostcode.Enabled = False
   txtConTel.Enabled = False
   txtConFax.Enabled = False
   txtConMobile.Enabled = False
   txtConEmail.Enabled = False

End If
 
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "SetButtonDetail", gErrhandler.LastErrMsg
End Sub


Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
          obj.Text = ""
      End If
   Next

   cboOrgOtherType.Text = ""
   cboConPrv.Text = ""
   cboDocPrv.Text = ""
   cboReceiptPrv.Text = ""

   MaskEdBox1.Text = gConstCardIDFormat
   MaskEdBox2.Text = gConstCardIDFormat
   
   mDocPrvID = ""
   mConPrvID = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

