VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS437 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   Enabled         =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraInPut 
      BackColor       =   &H00E8EFE0&
      Height          =   1695
      Left            =   30
      TabIndex        =   40
      Top             =   4800
      Width           =   11655
      Begin EMS.SmartTextBox txtOffeqName 
         Height          =   315
         Left            =   7080
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   195
         Width           =   4440
         _ExtentX        =   7832
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtOffEqNo 
         Height          =   315
         Left            =   7080
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   555
         Width           =   1700
         _ExtentX        =   2990
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   2
         Left            =   2880
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   195
         Width           =   2660
         _ExtentX        =   4683
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   2
         Left            =   2490
         TabIndex        =   19
         Top             =   200
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   2
         Left            =   1760
         TabIndex        =   18
         Top             =   195
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1560
         TabIndex        =   27
         Top             =   1275
         Width           =   9960
         _ExtentX        =   17568
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtOffEqModel 
         Height          =   315
         Left            =   7080
         TabIndex        =   26
         Top             =   915
         Width           =   4440
         _ExtentX        =   7832
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtOffEqProperty 
         Height          =   315
         Left            =   1560
         TabIndex        =   25
         Top             =   915
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtOffEqSerialNo 
         Height          =   315
         Left            =   9640
         TabIndex        =   24
         Top             =   555
         Width           =   1880
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   32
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
      Begin EMS.SmartTextBox txtOffEqMakeName 
         Height          =   315
         Index           =   1
         Left            =   2670
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   555
         Width           =   2865
         _ExtentX        =   5054
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtOffEqMakeCode 
         Height          =   315
         Index           =   1
         Left            =   1560
         TabIndex        =   21
         Top             =   560
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdOffEqMake 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2295
         TabIndex        =   22
         Top             =   560
         Width           =   375
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขครุภัณฑ์"
         Height          =   195
         Left            =   5805
         TabIndex        =   54
         Top             =   615
         Width           =   1200
      End
      Begin VB.Label lblOffEqNo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อครุภัณฑ์"
         Height          =   195
         Left            =   6255
         TabIndex        =   51
         Top             =   255
         Width           =   750
      End
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯ (ที่อยู่สินทรัพย์)"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   49
         Top             =   255
         Width           =   1500
      End
      Begin VB.Label lblRemark 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   825
         TabIndex        =   45
         Top             =   1335
         Width           =   675
      End
      Begin VB.Label lblOffEqSerialNo 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Serial No."
         Height          =   195
         Left            =   8880
         TabIndex        =   44
         Top             =   615
         Width           =   690
      End
      Begin VB.Label lblOffEqModel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ลักษณะ/คุณสมบัติ"
         Height          =   195
         Left            =   5760
         TabIndex        =   43
         Top             =   975
         Width           =   1245
      End
      Begin VB.Label lblOffEqProperty 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่นแบบ"
         Height          =   195
         Left            =   960
         TabIndex        =   42
         Top             =   975
         Width           =   540
      End
      Begin VB.Label lblOffEqMake 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   195
         Index           =   1
         Left            =   1200
         TabIndex        =   41
         Top             =   620
         Width           =   300
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8880
      TabIndex        =   29
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1200
      TabIndex        =   28
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1875
      Left            =   30
      TabIndex        =   32
      Top             =   30
      Width           =   11685
      Begin VB.CommandButton cmdOffEqMake 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   7095
         TabIndex        =   12
         Top             =   1080
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   7500
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   360
         Width           =   2640
         _ExtentX        =   4657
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   7095
         TabIndex        =   4
         Top             =   360
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   0
         Left            =   2880
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   360
         Width           =   2640
         _ExtentX        =   4657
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2480
         TabIndex        =   1
         Top             =   360
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   0
         Left            =   1710
         TabIndex        =   0
         Top             =   360
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   6330
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   720
         Width           =   1875
      End
      Begin VB.ComboBox cboOfType 
         Height          =   315
         Left            =   1710
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   720
         Width           =   3860
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10260
         TabIndex        =   16
         Top             =   780
         Width           =   1260
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10260
         TabIndex        =   15
         Top             =   360
         Width           =   1260
      End
      Begin EMS.SmartTextBox txtOfName 
         Height          =   315
         Left            =   1710
         TabIndex        =   14
         Top             =   1440
         Width           =   8430
         _ExtentX        =   14870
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
      Begin EMS.SmartTextBox txtBeginCode 
         Height          =   315
         Index           =   0
         Left            =   1710
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1080
         Width           =   520
         _ExtentX        =   926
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
      Begin EMS.SmartTextBox txtEndCode 
         Height          =   315
         Index           =   0
         Left            =   2420
         TabIndex        =   8
         Top             =   1080
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtBeginCode 
         Height          =   315
         Index           =   1
         Left            =   3885
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1080
         Width           =   520
         _ExtentX        =   926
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
      Begin EMS.SmartTextBox txtEndCode 
         Height          =   315
         Index           =   1
         Left            =   4640
         TabIndex        =   10
         Top             =   1080
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   1
         Left            =   6330
         TabIndex        =   3
         Top             =   360
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOffEqMakeName 
         Height          =   315
         Index           =   0
         Left            =   7500
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2640
         _ExtentX        =   4657
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtOffEqMakeCode 
         Height          =   315
         Index           =   0
         Left            =   6330
         TabIndex        =   11
         Top             =   1080
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblOffEqMake 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   195
         Index           =   0
         Left            =   6000
         TabIndex        =   50
         Top             =   1125
         Width           =   300
      End
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   6045
         TabIndex        =   47
         Top             =   375
         Width           =   180
      End
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์ฯ (ที่อยู่สินทรัพย์)"
         Height          =   195
         Index           =   0
         Left            =   100
         TabIndex        =   46
         Top             =   375
         Width           =   1500
      End
      Begin VB.Label Label15 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4470
         TabIndex        =   39
         Top             =   1125
         Width           =   75
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3620
         TabIndex        =   38
         Top             =   1125
         Width           =   180
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5310
         TabIndex        =   37
         Top             =   735
         Width           =   975
      End
      Begin VB.Label lblOfNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   400
         TabIndex        =   36
         Top             =   1125
         Width           =   1200
      End
      Begin VB.Label lblOfType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   490
         TabIndex        =   35
         Top             =   765
         Width           =   1110
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2280
         TabIndex        =   34
         Top             =   1125
         Width           =   75
      End
      Begin VB.Label lblOfName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   850
         TabIndex        =   33
         Top             =   1530
         Width           =   750
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   31
      Top             =   6600
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2805
      Left            =   30
      TabIndex        =   17
      Top             =   1935
      Width           =   11655
      _ExtentX        =   20558
      _ExtentY        =   4948
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS437.frx":0000
      FormatStyle(2)  =   "frmACCS437.frx":015C
      FormatStyle(3)  =   "frmACCS437.frx":020C
      FormatStyle(4)  =   "frmACCS437.frx":02C0
      FormatStyle(5)  =   "frmACCS437.frx":0398
      FormatStyle(6)  =   "frmACCS437.frx":0450
      FormatStyle(7)  =   "frmACCS437.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS437.frx":0550
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   30
      Top             =   6600
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS437"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS437"
Private Const SCREEN_ID = "ACCS437"
Private Const TITLE_NAME = "ข้อมูลรายละเอียดครุภัณฑ์เครื่องใช้สำนักงาน"
Private CountAct As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const TEXT_CBO_STATUS_FOR_USE = "ใช้งาน"
Private Const TEXT_CBO_STATUS_FOR_SELL = "จำหน่าย"
Private Const TEXT_CBO_STATUS_FOR_ALL = "ทั้งหมด"

Private mMode As Enum_ScrMode

Private mClsOrg As clsOrg

'GRID1
Private Enum COL
      C_NO
      C_ORG_FULL
      C_RENT_FULL
      C_OFF_EQ_NO
      C_ASSET_OFF_EQ_NAME
      C_OFF_EQ_MAKE_CODE
      C_OFF_EQ_MAKE_NAME
      C_OFF_EQ_PROPERTY
      C_OFF_EQ_MODEL
      C_OFF_EQ_SERIAL_NO
      C_PRICE
      C_RECIEVE_DATE
      C_OFF_EQ_USEFUL_LIFE
      C_ASSET_STATUS
      'hide
      C_OFF_EQ_ID
      C_OFF_EQ_MAKE_ID
      C_ORG_ID
      C_ORG_FULLCODE
      C_ORG_NAME
      C_RENT_ORG_ID
      C_RENT_ORG_FULLCODE
      C_RENT_ORG_NAME
      C_REMARK
      C_COUNT
End Enum

Private Enum MAKE_COL
   COL_SEQ
   COL_OFF_EQ_CODE
   COL_OFF_EQ_NAME
   COL_USE_FLAG
   COL_REMARK
   
   'hide
   
   COL_OFF_EQ_ID
   COL_CREATE_USER
   COL_CREATE_DATETIME
   COL_UPDATE_USER
   COL_UPDATE_DATETIME
   COL_COUNT1
End Enum

Private pDataOffEq() As OffEqType
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean

Private Sub cboOfType_Click()
On Error GoTo ErrHandle

   txtBeginCode(0).Text = pDataOffEq(cboOfType.listindex).Code
   txtBeginCode(1).Text = pDataOffEq(cboOfType.listindex).Code
   If cboOfType.Text = TEXT_CBO_STATUS_FOR_ALL Then
      txtEndCode(0).Text = ""
      txtEndCode(1).Text = ""
      txtBeginCode(0).Text = ""
      txtBeginCode(1).Text = ""
      txtEndCode(0).Locked = True
      txtEndCode(1).Locked = True
   Else
      txtEndCode(0).Locked = False
      txtEndCode(1).Locked = False
   End If
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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
   
   Call FillDetail
   mMode = Ready
   Call SetMode(Me, mMode)
   Call SetLocalMode(mMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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
   mMode = Edit
   Call SetMode(Me, mMode)
   Call SetLocalMode(mMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub cmdOffEqMake_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmACCS436
Set frm = New frmACCS436

   frm.show vbModal
   
   
   If frm.Choose Then
      txtOffEqMakeCode(Index).Text = frm.OffMakeCode
      txtOffEqMakeCode(Index).tag = frm.OffMakeID
      txtOffEqMakeName(Index).Text = frm.OffMakeName
   End If
   
   
   Call Unload(frm)
   Set frm = Nothing
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOffEqMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrgCode(Index), txtOrgName(Index))
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim pOffEqId As String
   
   pOffEqId = mCArray(grdData.row, COL.C_OFF_EQ_ID)
   
   If Not ValidateDataDetail Then GoTo BEFORE_EXIT
   If Not UpdOffEqList(grdData.row) Then GoTo BEFORE_EXIT
   Call LoadData(pOffEqId)
   
   If mCArray.ItemCount < 1 Then
      mMode = Initial
   Else
      mMode = Ready
      grdData.row = mCArray.FindPattern(COL.C_OFF_EQ_ID, pOffEqId)
   End If
   Call FillDetail
   Call SetMode(Me, mMode)
   Call SetLocalMode(mMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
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
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   Call FillDetail
   mMode = Ready
   Call SetMode(Me, mMode)
   Call SetLocalMode(mMode)
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   
   
   cmdSearch.tag = "SEARCH"
   cmdEdit.tag = "EDIT"
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadCboData
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode(mMode)
  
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


Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล (เจ้าของสินทรัพย์)", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล (ที่อยู่สินทรัพย์)", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลักษณะ/คุณสมบัติ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นแบบ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Serial No.", 4, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ได้มา", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 30
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ByVal pLastOffEqId As String = "") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   Set cls = New clsPipeData
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mskOrgCode(0).tag <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Left$(mskOrgCode(0).Text, 3)) Then GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode(1).tag <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", Left$(mskOrgCode(1).Text, 3)) Then GoTo BEFORE_EXIT
   End If
   
   If Not cboOfType.Text = TEXT_CBO_STATUS_FOR_ALL Then
      If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_ID", pDataOffEq(cboOfType.listindex).id) Then GoTo BEFORE_EXIT
      
      If txtEndCode(0).Text <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "FROM_OFF_EQ_NO", txtBeginCode(0).Text & "-" & Trim$(txtEndCode(0).Text)) Then GoTo BEFORE_EXIT
      End If
      
      If txtEndCode(1).Text <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "TO_OFF_EQ_NO", txtBeginCode(1).Text & "-" & Trim$(txtEndCode(1).Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If txtOffEqMakeCode(0).tag <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_CODE", Trim$(txtOffEqMakeCode(0).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If txtOfName.Text <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "ASSET_OFF_EQ_NAME", Trim$(txtOfName.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If cboStatus.Text = TEXT_CBO_STATUS_FOR_USE Then
      If Not SASDAddVar(gSaSc, pSASD, "ASSET_STATUS", A4_ASSET_STATUS_A) Then GoTo BEFORE_EXIT
   ElseIf cboStatus.Text = TEXT_CBO_STATUS_FOR_SELL Then
      If Not SASDAddVar(gSaSc, pSASD, "ASSET_STATUS", A4_ASSET_STATUS_I) Then GoTo BEFORE_EXIT
   End If

   If pLastOffEqId <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "LAST_OFF_EQ_ID", Trim$(pLastOffEqId)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A4_LstOffEqList", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   ReDim pData(COL.C_COUNT) As String
  
   Call cls.SetValue(COL.C_OFF_EQ_NO, "OFF_EQ_NO")
   Call cls.SetValue(COL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
   Call cls.SetValue(COL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
   Call cls.SetValue(COL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
   Call cls.SetValue(COL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
   Call cls.SetValue(COL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
   Call cls.SetValue(COL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
   
   Call cls.SetValue(COL.C_PRICE, "PRICE")
   Call cls.SetValue(COL.C_RECIEVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.C_OFF_EQ_USEFUL_LIFE, "OFF_EQ_USEFUL_LIFE")
   Call cls.SetValue(COL.C_ASSET_STATUS, "ASSET_STATUS")
   
   Call cls.SetValue(COL.C_ORG_ID, "OWN_ORG_ID")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "OWN_ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "OWN_ORG_NAME")

   Call cls.SetValue(COL.C_RENT_ORG_ID, "RENT_ORG_ID")
   Call cls.SetValue(COL.C_RENT_ORG_FULLCODE, "RENT_ORG_FULLCODE")
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")

   Call cls.SetValue(COL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
   Call cls.SetValue(COL.C_OFF_EQ_ID, "OFF_EQ_ID")
   Call cls.SetValue(COL.C_REMARK, "REMARK")


   For i = 0 To rowCount - 1
      pData(COL.C_NO) = i + 1
      
      pData(COL.C_OFF_EQ_NO) = cls.GetValue(COL.C_OFF_EQ_NO)
      pData(COL.C_ASSET_OFF_EQ_NAME) = cls.GetValue(COL.C_ASSET_OFF_EQ_NAME)
      pData(COL.C_OFF_EQ_MAKE_CODE) = cls.GetValue(COL.C_OFF_EQ_MAKE_CODE)
      pData(COL.C_OFF_EQ_MAKE_NAME) = cls.GetValue(COL.C_OFF_EQ_MAKE_NAME)
      pData(COL.C_OFF_EQ_SERIAL_NO) = cls.GetValue(COL.C_OFF_EQ_SERIAL_NO)
      pData(COL.C_OFF_EQ_PROPERTY) = cls.GetValue(COL.C_OFF_EQ_PROPERTY)
      pData(COL.C_OFF_EQ_MODEL) = cls.GetValue(COL.C_OFF_EQ_MODEL)
      
      pData(COL.C_PRICE) = Format_Number(cls.GetValue(COL.C_PRICE))
      pData(COL.C_RECIEVE_DATE) = ThaiDate(cls.GetValue(COL.C_RECIEVE_DATE))
      pData(COL.C_OFF_EQ_USEFUL_LIFE) = cls.GetValue(COL.C_OFF_EQ_USEFUL_LIFE)
      
      pData(COL.C_ORG_ID) = cls.GetValue(COL.C_ORG_ID)
      pData(COL.C_ORG_FULLCODE) = cls.GetValue(COL.C_ORG_FULLCODE)
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      
      pData(COL.C_RENT_ORG_ID) = cls.GetValue(COL.C_RENT_ORG_ID)
      pData(COL.C_RENT_ORG_FULLCODE) = cls.GetValue(COL.C_RENT_ORG_FULLCODE)
      pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
      
      pData(COL.C_OFF_EQ_MAKE_ID) = cls.GetValue(COL.C_OFF_EQ_MAKE_ID)
      pData(COL.C_OFF_EQ_ID) = cls.GetValue(COL.C_OFF_EQ_ID)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      
      pData(COL.C_ASSET_STATUS) = cls.GetValue(COL.C_ASSET_STATUS)
      If pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_A Then
         pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_A_DESC
      ElseIf pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_I Then
         pData(COL.C_ASSET_STATUS) = A4_ASSET_STATUS_I_DESC
      End If
      
      pData(COL.C_ORG_FULL) = FormatOrgCodeName(pData(COL.C_ORG_FULLCODE), pData(COL.C_ORG_NAME))
      pData(COL.C_RENT_FULL) = FormatOrgCodeName(pData(COL.C_RENT_ORG_FULLCODE), pData(COL.C_RENT_ORG_NAME))
      
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS437 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadCboData()
On Error GoTo ErrHandle

   Call LoadCboOffEqType(cboOfType, pDataOffEq, True)
   cboStatus.Clear
   cboStatus.AddItem TEXT_CBO_STATUS_FOR_USE
   cboStatus.AddItem TEXT_CBO_STATUS_FOR_SELL
   cboStatus.AddItem TEXT_CBO_STATUS_FOR_ALL
   
   cboOfType.listindex = cboOfType.ListCount - 1
   cboStatus.listindex = cboStatus.ListCount - 1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "loadCboData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function FillDetail() As Boolean
On Error GoTo ErrHandle
   Dim row As Long
   FillDetail = False
   
   Call ClearDetail
   
   If mCArray.ItemCount < 1 Then GoTo BEFORE_EXIT
   
   row = grdData.row
   
   mskOrgCode(2).Text = Format_Org(mCArray(row, COL.C_RENT_ORG_FULLCODE))
   mskOrgCode(2).tag = mCArray(row, COL.C_RENT_ORG_ID)
   txtOrgName(2).Text = mCArray(row, COL.C_RENT_ORG_NAME)
   
   txtOffEqMakeCode(1).Text = mCArray(row, COL.C_OFF_EQ_MAKE_CODE)
   txtOffEqMakeCode(1).tag = mCArray(row, COL.C_OFF_EQ_MAKE_ID)
   txtOffEqMakeName(1).Text = mCArray(row, COL.C_OFF_EQ_MAKE_NAME)
   txtOffEqModel.Text = mCArray(row, COL.C_OFF_EQ_MODEL)
   txtOffEqProperty.Text = mCArray(row, COL.C_OFF_EQ_PROPERTY)
   txtOffEqSerialNo.Text = mCArray(row, COL.C_OFF_EQ_SERIAL_NO)
   txtRemark.Text = mCArray(row, COL.C_REMARK)
   txtOffEqNo.Text = mCArray(row, COL.C_OFF_EQ_NO)
   txtOffeqName.Text = mCArray(row, COL.C_ASSET_OFF_EQ_NAME)
    
   FillDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "validateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim eERR As Enum_ErrorType
   ValidateData = False

   If Not AccValidate_Org_FromTo_Ex(mskOrgCode(0), txtOrgName(0), mskOrgCode(1), txtOrgName(1), lblOrg(0).Caption & "(จาก)", lblOrg(0).Caption & "(ถึง)", , , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         mLock.UnlockUI
         If mskOrgCode(0).Enabled And mskOrgCode(0).Visible Then mskOrgCode(0).SetFocus
      Else
         mLock.UnlockUI
         If mskOrgCode(1).Enabled And mskOrgCode(1).Visible Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtOffEqMakeCode(0).Text)) <> 0 Then
      If Len(Trim$(txtOffEqMakeCode(0).tag)) = 0 Then
         If Not LoadOffEqMake(0) Then
            mLock.UnlockUI
            If txtOffEqMakeCode(0).Enabled And txtOffEqMakeCode(0).Visible Then
               txtOffEqMakeCode(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   
   If Not AccValidate_TextBox_FromTo(txtEndCode(0), txtEndCode(1), lblOfNo.Caption & "(จาก)", lblOfNo.Caption & "(ถึง)") Then
      mLock.UnlockUI
      If txtEndCode(0).Enabled And txtEndCode(0).Visible Then txtEndCode(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateData")
   Err.Raise gErrhandler.LastErrNo, "validateData", gErrhandler.LastErrMsg
End Function


Private Function ValidateDataDetail() As Boolean
On Error GoTo ErrHandle
   Dim eERR As Enum_ErrorType
   ValidateDataDetail = False

   If Not AccValidate_Org_Ex(mskOrgCode(2), txtOrgName(2), lblOrg(2).Caption) Then
      mLock.UnlockUI
         mLock.UnlockUI
         If mskOrgCode(2).Enabled And mskOrgCode(2).Visible Then mskOrgCode(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtOffEqMakeCode(1).Text)) <> 0 Then
      If Len(Trim$(txtOffEqMakeCode(1).tag)) = 0 Then
         If Not LoadOffEqMake(1) Then
            mLock.UnlockUI
            If txtOffEqMakeCode(1).Enabled And txtOffEqMakeCode(1).Visible Then
               txtOffEqMakeCode(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   
   If Not AccValidate_TextBox_FromTo(txtEndCode(0), txtEndCode(1), lblOfNo.Caption & "(จาก)", lblOfNo.Caption & "(ถึง)") Then
      mLock.UnlockUI
      If txtEndCode(0).Enabled And txtEndCode(0).Visible Then txtEndCode(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   ValidateDataDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataDetail")
   Err.Raise gErrhandler.LastErrNo, "validateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtOrgName" And gUser.Org_Center = "Y" Then obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name <> "mskorg" And gUser.Org_Center = "Y" Then obj.Text = ClearMskEd(obj)
      End If
   Next
   cboOfType.listindex = cboOfType.ListCount - 1
   cboStatus.listindex = cboStatus.ListCount - 1
   
   Call ClearGrid
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
      Call ClearDetail
   End If
   
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode(mMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearDetail()
On Error GoTo ErrHandle
   
   mskOrgCode(2).Text = gConstOrgFormat
   mskOrgCode(2).tag = ""
   txtOrgName(2).Text = ""
   txtOffEqMakeCode(1).Text = ""
   txtOffEqMakeCode(1).tag = ""
   txtOffEqMakeName(1).Text = ""
   txtOffEqModel.Text = ""
   txtOffEqProperty.Text = ""
   txtOffEqSerialNo.Text = ""
   txtRemark.Text = ""
   txtOffEqNo.Text = ""
   txtOffeqName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Call FillDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   mskOrgCode(Index).tag = ""
   txtOrgName(Index).Text = ""
   If Index = 2 Then GoTo BEFORE_EXIT
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrgCode(Index)) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrgCode(Index)) Then
         mskOrgCode(Index).Text = mClsOrg.ORG_FULLCODE
         mskOrgCode(Index).tag = mClsOrg.ORG_ID
         txtOrgName(Index).Text = mClsOrg.org_name
      Else
         mskOrgCode(Index).Text = gConstOrgFormat
      End If
   End If

BEFORE_EXIT:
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

Private Sub txtBeginCode_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBeginCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtEndCode_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEndCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqMakeCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtOffEqMakeName(Index).Text = ""
   txtOffEqMakeCode(Index).tag = ""
   If Index = 1 Then GoTo BEFORE_EXIT
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOffEqMakeCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtOffEqMakeCode(Index).Text) = "" Then GoTo BEFORE_EXIT
   If Not LoadOffEqMake(Index) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOffEqMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOfName_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOfName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode(pmode As Enum_ScrMode)
On Error GoTo ErrHandle

Dim blnReady As Boolean
Dim blnInitial As Boolean
Dim blnEdit As Boolean

   Select Case pmode
      Case Ready
          blnReady = True
      Case Edit
         blnEdit = True
      Case Initial
         blnInitial = True
   End Select
   
   
   grdData.Enabled = Not blnEdit
   
   cmdClear.Visible = blnReady Or blnInitial
   cmdClear.Enabled = blnReady Or blnInitial
   
   mskOrgCode(0).Enabled = Not blnEdit
   cmdOrg(0).Enabled = Not blnEdit
   mskOrgCode(1).Enabled = Not blnEdit
   cmdOrg(1).Enabled = Not blnEdit
   cmdOffEqMake(0).Enabled = Not blnEdit
   txtOffEqMakeCode(0).Locked = blnEdit
   
   cboOfType.Enabled = Not blnEdit
   cboStatus.Enabled = Not blnEdit
   txtEndCode(0).Locked = blnEdit
   txtEndCode(1).Locked = blnEdit
   txtOfName.Locked = blnEdit
   
   mskOrgCode(2).Enabled = blnEdit
   cmdOrg(2).Enabled = blnEdit
   cmdOffEqMake(1).Enabled = blnEdit
   txtOffEqMakeCode(1).Locked = Not blnEdit
   txtOffEqSerialNo.Locked = Not blnEdit
   txtOffEqProperty.Locked = Not blnEdit
   txtOffEqModel.Locked = Not blnEdit
   txtRemark.Locked = Not blnEdit
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOfName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadOffEqMake(Index As Integer) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
   
   LoadOffEqMake = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_MAKE_CODE", txtOffEqMakeCode(Index).Text) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A4_LstOffEqMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   rowCount = val(sData)
   
   Set cls = New clsPipeData
   ReDim pData(MAKE_COL.COL_COUNT1) As String
   
   With cls
      If Not .init(gSaSc, ColumnPipe, rowCount, MAKE_COL.COL_COUNT1, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(MAKE_COL.COL_OFF_EQ_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(MAKE_COL.COL_OFF_EQ_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(MAKE_COL.COL_OFF_EQ_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(MAKE_COL.COL_USE_FLAG, "USE_FLAG")
      Call .SetValue(MAKE_COL.COL_REMARK, "REMARK")
      Call .SetValue(MAKE_COL.COL_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_CREATE_USER, "CREATE_USER")
      Call .SetValue(MAKE_COL.COL_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(MAKE_COL.COL_UPDATE_USER, "UPDATE_USER")
      
      For i = 1 To rowCount
         pData(MAKE_COL.COL_SEQ) = Format_Number(i, 0)
         pData(MAKE_COL.COL_OFF_EQ_ID) = .GetValue(MAKE_COL.COL_OFF_EQ_ID)
         pData(MAKE_COL.COL_OFF_EQ_CODE) = .GetValue(MAKE_COL.COL_OFF_EQ_CODE)
         pData(MAKE_COL.COL_OFF_EQ_NAME) = .GetValue(MAKE_COL.COL_OFF_EQ_NAME)
         pData(MAKE_COL.COL_USE_FLAG) = .GetValue(MAKE_COL.COL_USE_FLAG)
         pData(MAKE_COL.COL_REMARK) = .GetValue(MAKE_COL.COL_REMARK)
         pData(MAKE_COL.COL_CREATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_CREATE_DATETIME))
         pData(MAKE_COL.COL_CREATE_USER) = .GetValue(MAKE_COL.COL_CREATE_USER)
         pData(MAKE_COL.COL_UPDATE_DATETIME) = ThaiDate(.GetValue(MAKE_COL.COL_UPDATE_DATETIME))
         pData(MAKE_COL.COL_UPDATE_USER) = .GetValue(MAKE_COL.COL_UPDATE_USER)
         
         txtOffEqMakeCode(Index).Text = pData(MAKE_COL.COL_OFF_EQ_CODE)
         txtOffEqMakeCode(Index).tag = pData(MAKE_COL.COL_OFF_EQ_ID)
         txtOffEqMakeName(Index).Text = pData(MAKE_COL.COL_OFF_EQ_NAME)
      Next i
      
   End With
   
   LoadOffEqMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadOffEqMake")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function UpdOffEqList(rowindex As Long) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   Dim lngRecordCount As Long
   Dim lngOffEqNoRecordCount As Long
   
   UpdOffEqList = False
   
   strServiceName = "A4_UpdOffEqList"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_ID", mCArray(rowindex, COL.C_OFF_EQ_ID)) Then GoTo BEFORE_EXIT
   
   If Trim$(mskOrgCode(2).tag) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "RENT_ORG_ID", Trim$(mskOrgCode(2).tag)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOffEqMakeCode(1).tag) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_MAKE_ID", Trim$(txtOffEqMakeCode(1).tag)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOffEqModel.Text) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_MODEL", Trim$(txtOffEqModel.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOffEqProperty.Text) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_PROPERTY", Trim$(txtOffEqProperty.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOffEqSerialNo.Text) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_EQ_SERIAL_NO", Trim$(txtOffEqSerialNo.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRemark.Text) <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   End If
 
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT
   
   UpdOffEqList = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdOffEqList")
   Err.Raise gErrhandler.LastErrNo, "UpdateRegOfficeEquipDoc", gErrhandler.LastErrMsg
End Function
