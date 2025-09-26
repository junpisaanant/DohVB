VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS716 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7425
   ClientLeft      =   240
   ClientTop       =   1785
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7425
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยืนยันการโอน"
      Height          =   300
      Index           =   0
      Left            =   5820
      TabIndex        =   55
      Top             =   6750
      Width           =   1600
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   60
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   50
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   52
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3525
      TabIndex        =   53
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4665
      TabIndex        =   54
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearchF20 
      Caption         =   "ค้นหา พ. 20"
      Height          =   300
      Left            =   8160
      TabIndex        =   56
      Top             =   6750
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   62
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdTRANS_JOURNAL_DATETIME 
         Height          =   300
         Left            =   8850
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   11145
         Style           =   1  'Graphical
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1350
         Width           =   315
      End
      Begin VB.CommandButton cmdView3 
         Caption         =   "..."
         Height          =   300
         Left            =   3960
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6345
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdView1 
         Caption         =   "..."
         Height          =   300
         Left            =   3960
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin EMS.SmartTextBox txtTranNo 
         Height          =   315
         Left            =   1920
         TabIndex        =   0
         Top             =   270
         Width           =   1995
         _ExtentX        =   3519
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
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9270
         TabIndex        =   63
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
      Begin EMS.SmartTextBox txtUpdateUser 
         Height          =   315
         Left            =   6345
         TabIndex        =   64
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3255
         TabIndex        =   65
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
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   600
         TabIndex        =   66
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
      Begin EMS.SmartTextBox txtFromOrg 
         Height          =   315
         Left            =   1710
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   990
         Width           =   4065
         _ExtentX        =   7170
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
      Begin EMS.SmartTextBox txtToOrg 
         Height          =   315
         Left            =   1710
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1350
         Width           =   4065
         _ExtentX        =   7170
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
      Begin EMS.SmartTextBox txtRound 
         Height          =   315
         Left            =   10035
         TabIndex        =   61
         TabStop         =   0   'False
         Top             =   270
         Width           =   270
         _ExtentX        =   476
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtTranCrossNo 
         Height          =   315
         Left            =   1920
         TabIndex        =   6
         Top             =   630
         Width           =   1995
         _ExtentX        =   3519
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
      Begin EMS.SmartTextBox txtTranCrossDate 
         Height          =   315
         Left            =   4770
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   630
         Width           =   975
         _ExtentX        =   1720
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
      Begin EMS.SmartTextBox txtOrder 
         Height          =   315
         Left            =   7200
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   630
         Width           =   2415
         _ExtentX        =   4260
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
      Begin EMS.SmartTextBox txtEtcDoc 
         Height          =   315
         Left            =   7200
         TabIndex        =   12
         Top             =   990
         Width           =   2415
         _ExtentX        =   4260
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
      Begin EMS.SmartTextBox txtSendDoc 
         Height          =   315
         Left            =   7200
         TabIndex        =   16
         Top             =   1350
         Width           =   2415
         _ExtentX        =   4260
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
      Begin EMS.SmartTextBox txtSeller 
         Height          =   315
         Left            =   7200
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   1710
         Width           =   4335
         _ExtentX        =   7646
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1710
         TabIndex        =   19
         Top             =   1710
         Width           =   4065
         _ExtentX        =   7170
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5325
         TabIndex        =   2
         Top             =   270
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   10020
         TabIndex        =   13
         Top             =   990
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   10020
         TabIndex        =   17
         Top             =   1350
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrderDate 
         Height          =   315
         Left            =   10020
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   630
         Width           =   1095
         _ExtentX        =   1931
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   11145
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   990
         Width           =   315
      End
      Begin EMS.SmartTextBox txtBUDGET_YEAR 
         Height          =   315
         Left            =   10410
         TabIndex        =   86
         TabStop         =   0   'False
         Top             =   270
         Width           =   450
         _ExtentX        =   794
         _ExtentY        =   556
         Alignment       =   1
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskTRANS_DATE 
         Height          =   300
         Left            =   7830
         TabIndex        =   4
         Top             =   270
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   150
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   2160
         Width           =   4245
         _ExtentX        =   7488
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3675
         Index           =   1
         Left            =   150
         TabIndex        =   98
         Top             =   2520
         Width           =   11355
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   8175
            Picture         =   "frmEMSS716.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   2100
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   8150
            Picture         =   "frmEMSS716.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   915
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   2510
            Picture         =   "frmEMSS716.frx":0E00
            Style           =   1  'Graphical
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   3240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   2510
            Picture         =   "frmEMSS716.frx":1500
            Style           =   1  'Graphical
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   2070
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   2510
            Picture         =   "frmEMSS716.frx":1C00
            Style           =   1  'Graphical
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   915
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   1410
            TabIndex        =   25
            Top             =   915
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAuditPosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   24
            Top             =   555
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.SmartTextBox txtAccPosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   28
            Top             =   1710
            Width           =   2700
            _ExtentX        =   4763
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   4
            Left            =   1410
            TabIndex        =   29
            Top             =   2070
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSenderPosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   32
            Top             =   2880
            Width           =   2700
            _ExtentX        =   4763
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   5
            Left            =   1410
            TabIndex        =   33
            Top             =   3240
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprPosition 
            Height          =   315
            Left            =   7050
            TabIndex        =   36
            Top             =   540
            Width           =   2700
            _ExtentX        =   4763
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   6
            Left            =   7050
            TabIndex        =   37
            Top             =   915
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtHeadOffPosition 
            Height          =   315
            Left            =   7065
            TabIndex        =   40
            Top             =   1740
            Width           =   2700
            _ExtentX        =   4763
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   7
            Left            =   7065
            TabIndex        =   41
            Top             =   2100
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboAuditName 
            Height          =   315
            Left            =   1410
            TabIndex        =   23
            Top             =   210
            Width           =   2700
            _ExtentX        =   4763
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
            Left            =   1410
            TabIndex        =   27
            Top             =   1350
            Width           =   2700
            _ExtentX        =   4763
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
            Left            =   1410
            TabIndex        =   31
            Top             =   2520
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboApprName 
            Height          =   315
            Left            =   7020
            TabIndex        =   35
            Top             =   210
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboHeadOffName 
            Height          =   315
            Left            =   7050
            TabIndex        =   39
            Top             =   1380
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label lblHeadOffDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6690
            TabIndex        =   118
            Top             =   2100
            Width           =   315
         End
         Begin VB.Label lblHeadOffSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6645
            TabIndex        =   117
            Top             =   1455
            Width           =   360
         End
         Begin VB.Label lblHeadOffPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6405
            TabIndex        =   116
            Top             =   1740
            Width           =   600
         End
         Begin VB.Label lblHeadOff 
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้า ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   435
            Left            =   9810
            TabIndex        =   115
            Top             =   1335
            Width           =   1335
         End
         Begin VB.Label lblAppr 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9810
            TabIndex        =   114
            Top             =   270
            Width           =   525
         End
         Begin VB.Label lblApprPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6390
            TabIndex        =   113
            Top             =   555
            Width           =   600
         End
         Begin VB.Label lblApprSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6630
            TabIndex        =   112
            Top             =   270
            Width           =   360
         End
         Begin VB.Label lblApprDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6675
            TabIndex        =   111
            Top             =   915
            Width           =   315
         End
         Begin VB.Label lblSender 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   110
            Top             =   2595
            Width           =   570
         End
         Begin VB.Label lblSenderPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   109
            Top             =   2880
            Width           =   600
         End
         Begin VB.Label lblSenderSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   108
            Top             =   2595
            Width           =   360
         End
         Begin VB.Label lblSendDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   107
            Top             =   3240
            Width           =   315
         End
         Begin VB.Label lblAcc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   106
            Top             =   1425
            Width           =   885
         End
         Begin VB.Label lblAccPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   105
            Top             =   1710
            Width           =   600
         End
         Begin VB.Label lblAccSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   104
            Top             =   1410
            Width           =   360
         End
         Begin VB.Label lblAccDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   103
            Top             =   2070
            Width           =   315
         End
         Begin VB.Label lblAuditDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   102
            Top             =   915
            Width           =   315
         End
         Begin VB.Label lblAuditPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   101
            Top             =   555
            Width           =   600
         End
         Begin VB.Label lblAudit 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   100
            Top             =   270
            Width           =   780
         End
         Begin VB.Label lblAuditSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   99
            Top             =   270
            Width           =   360
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3675
         Index           =   0
         Left            =   150
         TabIndex        =   119
         Top             =   2520
         Width           =   11355
         Begin GridEX20.GridEX grdData 
            Height          =   3285
            Left            =   120
            TabIndex        =   22
            Top             =   240
            Width           =   11115
            _ExtentX        =   19606
            _ExtentY        =   5794
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp7        =   0
            ColumnsCount    =   7
            Column(1)       =   "frmEMSS716.frx":2300
            Column(2)       =   "frmEMSS716.frx":2468
            Column(3)       =   "frmEMSS716.frx":25B0
            Column(4)       =   "frmEMSS716.frx":2700
            Column(5)       =   "frmEMSS716.frx":2870
            Column(6)       =   "frmEMSS716.frx":29C4
            Column(7)       =   "frmEMSS716.frx":2AE8
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS716.frx":2C28
            FormatStyle(2)  =   "frmEMSS716.frx":2D84
            FormatStyle(3)  =   "frmEMSS716.frx":2E34
            FormatStyle(4)  =   "frmEMSS716.frx":2EE8
            FormatStyle(5)  =   "frmEMSS716.frx":2FC0
            FormatStyle(6)  =   "frmEMSS716.frx":3078
            ImageCount      =   0
            PrinterProperties=   "frmEMSS716.frx":3158
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3675
         Index           =   2
         Left            =   150
         TabIndex        =   89
         Top             =   2520
         Width           =   11355
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   9
            Left            =   7430
            Picture         =   "frmEMSS716.frx":3330
            Style           =   1  'Graphical
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   1800
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   8
            Left            =   2510
            Picture         =   "frmEMSS716.frx":3A30
            Style           =   1  'Graphical
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   1785
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   8
            Left            =   1410
            TabIndex        =   44
            Top             =   1785
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtStorePosition 
            Height          =   315
            Left            =   1410
            TabIndex        =   43
            Top             =   1425
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.SmartTextBox txtHeadStorePosition 
            Height          =   315
            Left            =   6330
            TabIndex        =   47
            Top             =   1440
            Width           =   2700
            _ExtentX        =   4763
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   9
            Left            =   6360
            TabIndex        =   48
            Top             =   1800
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboStoreName 
            Height          =   315
            Left            =   1410
            TabIndex        =   42
            Top             =   1080
            Width           =   2700
            _ExtentX        =   4763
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
         Begin EMS.ComboSelect cboHeadStoreName 
            Height          =   315
            Left            =   6330
            TabIndex        =   46
            Top             =   1080
            Width           =   2700
            _ExtentX        =   4763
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
         Begin VB.Label lblHeadStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9120
            TabIndex        =   97
            Top             =   1095
            Width           =   810
         End
         Begin VB.Label lblHeadStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5670
            TabIndex        =   96
            Top             =   1440
            Width           =   600
         End
         Begin VB.Label lblHeadStoreSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5910
            TabIndex        =   95
            Top             =   1095
            Width           =   360
         End
         Begin VB.Label lblHeadStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5955
            TabIndex        =   94
            Top             =   1800
            Width           =   315
         End
         Begin VB.Label lblStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1005
            TabIndex        =   93
            Top             =   1785
            Width           =   315
         End
         Begin VB.Label lblStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   92
            Top             =   1425
            Width           =   600
         End
         Begin VB.Label lblStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4230
            TabIndex        =   91
            Top             =   1095
            Width           =   960
         End
         Begin VB.Label lblStoreSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   960
            TabIndex        =   90
            Top             =   1095
            Width           =   360
         End
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7740
         TabIndex        =   88
         Top             =   2250
         Width           =   555
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่โอน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7185
         TabIndex        =   87
         Top             =   270
         Width           =   600
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   930
         TabIndex        =   85
         Top             =   1710
         Width           =   735
      End
      Begin VB.Label lblTranCross 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบเบิกข้ามศูนย์ฯ เลขที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   60
         TabIndex        =   84
         Top             =   630
         Width           =   1815
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4320
         TabIndex        =   83
         Top             =   630
         Width           =   375
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสั่งซื้อ / จ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5700
         TabIndex        =   82
         Top             =   630
         Width           =   1455
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9600
         TabIndex        =   81
         Top             =   690
         Width           =   375
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เอกสารอื่นเลขที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6060
         TabIndex        =   80
         Top             =   990
         Width           =   1095
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9600
         TabIndex        =   79
         Top             =   1050
         Width           =   375
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบส่งของผู้ขายเลขที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   78
         Top             =   1350
         Width           =   1395
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9600
         TabIndex        =   77
         Top             =   1410
         Width           =   375
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้ขาย"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6420
         TabIndex        =   76
         Top             =   1710
         Width           =   735
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "งวด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   9315
         TabIndex        =   75
         Top             =   270
         Width           =   675
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   225
         TabIndex        =   74
         Top             =   1350
         Width           =   1440
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   135
         TabIndex        =   73
         Top             =   990
         Width           =   1530
      End
      Begin VB.Label lblTranDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4455
         TabIndex        =   72
         Top             =   270
         Width           =   840
      End
      Begin VB.Label lblTranNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบโอนย้ายเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   720
         TabIndex        =   71
         Top             =   270
         Width           =   1155
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   70
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8280
         TabIndex        =   69
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2535
         TabIndex        =   68
         Top             =   6300
         Width           =   690
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   120
         TabIndex        =   67
         Top             =   6300
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   58
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   57
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   51
      Top             =   6750
      Width           =   1100
   End
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยกเลิกการโอน"
      Height          =   300
      Index           =   1
      Left            =   5820
      TabIndex        =   120
      Top             =   6750
      Width           =   1600
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS716"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mReport As Object
Private mVSP As SVSP
Private mMode As Enum_ScrMode
Private mOldTranNo As String
Public mLogin As Boolean
Private mLock As clsLockUI
Private mAgrd As CGrdArray
Private mGrdData As CGridEX
Private mServiceName As String

Private Const MODULE_NAME = "frmEMSS716"
Private Const FORM_TITLE = "การโอนย้ายอะไหล่ จากการซื้อข้ามศูนย์เครื่องจักรกล"
Private Const SCREEN_ID = "EMSS716"

Private Const CH_COLUMN = 31
Private Const CH_TRANS_ID = 0
Private Const CH_DOC_NO = 1
Private Const CH_DOC_DATE = 2
Private Const CH_PAYMENT_PERIOD = 3
Private Const CH_F020_ID = 4
Private Const CH_F020_NO = 5
Private Const CH_F020_DATE = 6
Private Const CH_F128_ID = 7
Private Const CH_F128_NO = 8
Private Const CH_F128_DATE = 9
Private Const CH_REF_DOC_NO = 10
Private Const CH_REF_DOC_DATE = 11
Private Const CH_INV_DOC_NO = 12
Private Const CH_INV_DOC_DATE = 13
Private Const CH_SUPPLIER_NAME = 14
Private Const CH_REMARK = 15
Private Const CH_CREATE_USER = 16
Private Const CH_CREATE_DATETIME = 17
Private Const CH_UPDATE_USER = 18
Private Const CH_UPDATE_DATETIME = 19
Private Const CH_FROM_ORG_ID = 20
Private Const CH_FROM_ORG_CODE = 21
Private Const CH_FROM_ORG_NAME = 22
Private Const CH_TO_ORG_ID = 23
Private Const CH_TO_ORG_CODE = 24
Private Const CH_TO_ORG_NAME = 25
Private Const CH_TRANS_DATE = 26
Private Const CH_REC_DATE = 27
Private Const CH_TRANS_JOURNAL_DATETIME = 28
Private Const CH_REC_JOURNAL_DATETIME = 29
Private Const CH_BUDGET_YEAR = 30


Private mData(0 To CH_COLUMN - 1) As String

Private Const C20_FROM_ORG_ID = 0
Private Const C20_FROM_ORG_CODE = 1
Private Const C20_FROM_ORG_NAME = 2
Private Const C20_TO_ORG_ID = 3
Private Const C20_TO_ORG_CODE = 4
Private Const C20_TO_ORG_NAME = 5
Private Const C20_F020_ID = 6
Private Const C20_F128_ID = 7
Private Const C20_F128_NO = 8
Private Const C20_F020_DATE = 9
Private Const C20_F128_DATE = 10
Private Const C20_PART_ORDER = 11
Private Const C20_PART_ID = 12
Private Const C20_PART_CODE = 13
Private Const C20_PART_NAME = 14
Private Const C20_MAKE_ID = 15
Private Const C20_MAKE_CODE = 16
Private Const C20_MAKE_NAME = 17
Private Const C20_UNIT_ID = 18
Private Const C20_UNIT_CODE = 19
Private Const C20_UNIT_SHORT_NAME = 20
Private Const C20_QUANTITY = 21
Private Const C20_TOTAL_PRICE = 22
Private Const C20_SUPPLIER_ID = 23
Private Const C20_SUPPLIER_CODE = 24
Private Const C20_SUPPLIER_NAME = 25

Private Const CG_PART_ID = 1
Private Const CG_PART_CODE = 2
Private Const CG_PART_NAME = 3
Private Const CG_MAKE_ID = 4
Private Const CG_MAKE_CODE = 5
Private Const CG_MAKE_NAME = 6
Private Const CG_UNIT_ID = 7
Private Const CG_UNIT_CODE = 8
Private Const CG_UNIT_SHORT_NAME = 9
Private Const CG_QUANTITY = 10
'Private Const CG_PRICE = 11
'Private Const CG_TRANS_ORDER_N = 12
Private Const CG_TOTAL_PRICE = 11

Private Const C_Column = 12
Private Const C_SEQ = 0
Private Const C_QUANTITY = 1
Private Const C_UNIT_SHORT_NAME = 2
Private Const C_MAKE_CODE = 3
Private Const C_PART_CODE = 4
Private Const C_PART_NAME = 5
Private Const C_PRICE_TOTAL = 6
Private Const C_PART_ID = 7
Private Const C_MAKE_ID = 8
Private Const C_MAKE_NAME = 9
Private Const C_UNIT_ID = 10
Private Const C_UNIT_CODE = 11

Private mOrg_Code As String

Private Const CONST_TRANS_FLAG_REC_OPEN = "O"
Private Const CONST_TRANS_FLAG_REC_NO = "N"
Private Const CONST_TRANS_FLAG_REC_YES = "Y"

Private Const CONST_TRANS_FLAG_REC_OPEN_DESC = "จัดทำเอกสาร"
Private Const CONST_TRANS_FLAG_REC_NO_DESC = "ยืนยันการโอน"
Private Const CONST_TRANS_FLAG_REC_YES_DESC = "ตรวจรับแล้ว"

Private Const MSKDATE_INDEX_AUDIT_NAME = 3
Private Const MSKDATE_INDEX_ACCNAME = 4
Private Const MSKDATE_INDEX_SENDER_NAME = 5
Private Const MSKDATE_INDEX_APPR_NAME = 6
Private Const MSKDATE_INDEX_HEADOFF_NAME = 7
Private Const MSKDATE_INDEX_STORE_NAME = 8
Private Const MSKDATE_INDEX_HEADSTORE_NAME = 9

Private lost_focus_txtTranCrossNo As String
Private lost_focus_txtTranNo As String
Private mOld_Doc_no As String
Private mStatus As String
Private mFlagEditForApprove As Boolean
Private lngErrOut As Long

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not mLock.LockUI Then
         Exit Sub
      End If
      If Not E7_DelTransPro(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      Call ClearField
      Call SetButton(Initial)
   Else
      If Not mLock.LockUI Then
         Exit Sub
      End If
      
      GoTo BEFORE_EXIT
   End If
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
Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Hide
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

Public Function Login() As Boolean
    
   Login = True
   
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mReport = New clsRptEMSF701
   mReport.C_DOC_NO = Trim$(txtTranNo.Text)
   mReport.C_FORM_NUMBER = "EMSS716"
   mReport.c_SERVICE_OPTION = "F"
   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
   If mReport.ShowData Then
      Call Openform_Child(frmPreview, frmMain.hWnd, True)
   End If
   Set mVSP = Nothing
   Set mReport = Nothing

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   Call SearchTransPro
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SearchP20()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   frmEMSS727.lSTATUS = "Y"
   frmEMSS727.ServiceOption = "T"
   frmEMSS727.show vbModal
   If frmEMSS727.gConfirm Then
      txtTranCrossNo.Text = frmEMSS727.gF020_no
      txtTranCrossDate.Text = frmEMSS727.gF020_date
      If E7_GetF020(pErrCode) Then
         txtTranNo.Enabled = True
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         
         If Len(Trim$(mData(CH_FROM_ORG_CODE))) < 5 Then
            mOrg_Code = mData(CH_FROM_ORG_CODE) & "-" & gUser.Org_SubCode
         Else
            mOrg_Code = mData(CH_FROM_ORG_CODE)
         End If
         txtFromOrg.Text = mOrg_Code & " " & mData(CH_FROM_ORG_NAME)
         
         If Len(Trim$(mData(CH_TO_ORG_CODE))) < 5 Then
            mOrg_Code = mData(CH_TO_ORG_CODE) & "-" & gUser.Org_SubCode
         Else
            mOrg_Code = mData(CH_TO_ORG_CODE)
         End If
         txtToOrg.Text = mOrg_Code & " " & mData(CH_TO_ORG_NAME)
         
         txtRemark.Enabled = True
         txtOrder.Text = mData(CH_F128_NO)
         txtOrderDate.Text = BCDate(UserDate(mData(CH_F128_DATE), True))
         txtEtcDoc.Enabled = True
         mskDate(1).Enabled = True
         cmdDate(1).Enabled = True
         txtSendDoc.Enabled = True
         mskDate(2).Enabled = True
         cmdDate(2).Enabled = True
         txtSeller.Enabled = True
         txtSeller.Text = mData(CH_SUPPLIER_NAME)
         txtSeller.Enabled = False
         lost_focus_txtTranCrossNo = Trim$(txtTranCrossNo.Text)
      Else
          txtTranCrossDate.Text = ""
      End If
   End If
   'Unload frmEMSS727
   Call Unload(frmEMSS727)
   Set frmEMSS727 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchP20")
   Err.Raise gErrhandler.LastErrNo, "SearchP20", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearchF20_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SearchP20
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF20_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E7_GetTransPro(ByRef ErlngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim tmpStatus As String
Dim pData() As String
Dim pData2(C_Column - 1) As String
Dim i As Long
Dim blnCondition As Boolean

   E7_GetTransPro = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc
   
   For i = LBound(mData()) To UBound(mData)
      mData(i) = ""
   Next i
   mAgrd.Clear
   If Not sCode = "" Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "F") Then GoTo BEFORE_EXIT
   mServiceName = "E7_GetTransPro"
   
'   lngSout = gSASc.CallService(mServiceName, lngSin, CALL_SERVICE_TIMEOUT_TRANSECTION)
'   If lngSout <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_GetTransPro", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   Call ClearField("txtTranNo")
   
   sData = gSASc.SASDGetValue(lngSout, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mGrdData.Rebind
      'Call ClearField
      'E7_GetTransPro = True
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(lngSout, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   RowCount = val(sData)

   
   mData(CH_TRANS_ID) = gSASc.SASDGetValue(lngSout, "TRANS_ID")
   mData(CH_DOC_NO) = gSASc.SASDGetValue(lngSout, "DOC_NO")
   mData(CH_DOC_DATE) = gSASc.SASDGetValue(lngSout, "DOC_DATE")
   mData(CH_PAYMENT_PERIOD) = gSASc.SASDGetValue(lngSout, "PAYMENT_PERIOD")
   mData(CH_BUDGET_YEAR) = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   mData(CH_F020_ID) = gSASc.SASDGetValue(lngSout, "F020_ID")
   mData(CH_F020_NO) = gSASc.SASDGetValue(lngSout, "F020_NO")
   mData(CH_F020_DATE) = gSASc.SASDGetValue(lngSout, "F020_DATE")
   mData(CH_F128_ID) = gSASc.SASDGetValue(lngSout, "F128_ID")
   mData(CH_F128_NO) = gSASc.SASDGetValue(lngSout, "F128_NO")
   mData(CH_F128_DATE) = gSASc.SASDGetValue(lngSout, "F128_DATE")
   mData(CH_REF_DOC_NO) = gSASc.SASDGetValue(lngSout, "REF_DOC_NO")
   mData(CH_REF_DOC_DATE) = gSASc.SASDGetValue(lngSout, "REF_DOC_DATE")
   mData(CH_INV_DOC_NO) = gSASc.SASDGetValue(lngSout, "INV_DOC_NO")
   mData(CH_INV_DOC_DATE) = gSASc.SASDGetValue(lngSout, "INV_DOC_DATE")
   mData(CH_SUPPLIER_NAME) = gSASc.SASDGetValue(lngSout, "SUPPLIER_NAME")
   mData(CH_REMARK) = gSASc.SASDGetValue(lngSout, "REMARK")
   mData(CH_CREATE_USER) = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   mData(CH_CREATE_DATETIME) = gSASc.SASDGetValue(lngSout, "CREATE_DATETIME")
   mData(CH_UPDATE_USER) = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   mData(CH_UPDATE_DATETIME) = gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME")
   mData(CH_FROM_ORG_ID) = gSASc.SASDGetValue(lngSout, "FROM_ORG_ID")
   mData(CH_FROM_ORG_CODE) = gSASc.SASDGetValue(lngSout, "FROM_ORG_CODE")
   mData(CH_FROM_ORG_NAME) = gSASc.SASDGetValue(lngSout, "FROM_ORG_NAME")
   mData(CH_TO_ORG_ID) = gSASc.SASDGetValue(lngSout, "TO_ORG_ID")
   mData(CH_TO_ORG_CODE) = gSASc.SASDGetValue(lngSout, "TO_ORG_CODE")
   mData(CH_TO_ORG_NAME) = gSASc.SASDGetValue(lngSout, "TO_ORG_NAME")
   mData(CH_TRANS_JOURNAL_DATETIME) = gSASc.SASDGetValue(lngSout, "TRANS_JOURNAL_DATETIME")
   mData(CH_TRANS_DATE) = gSASc.SASDGetValue(lngSout, "TRANS_DATE")
   
   mStatus = SASDGetValue(gSASc, lngSout, "FLAG_REC")
   lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mStatus)
   
   cboAuditName.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_NAME")
   txtAuditPosition.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_AUDIT_DATE")
   mskDate(3).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboAccName.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_NAME")
   txtAccPosition.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_ACC_DATE")
   mskDate(4).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboSenderName.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_NAME")
   txtSenderPosition.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_SENDER_DATE")
   mskDate(5).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_NAME")
   txtApprPosition.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_APPR_DATE")
   mskDate(6).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboHeadOffName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_NAME")
   txtHeadOffPosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_DATE")
   mskDate(7).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_NAME")
   txtStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_STORE_DATE")
   mskDate(8).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   cboHeadStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_NAME")
   txtHeadStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_POS")
   sData = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_DATE")
   mskDate(9).Text = IIf(sData <> "", ThaiDate(sData), gConstMskDate)
   
   
   mAgrd.Clear
   For i = 0 To RowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, lngSout, "RECORD", i), "|")
      pData2(C_SEQ) = i + 1
      pData2(C_QUANTITY) = Format_Number(pData(CG_QUANTITY), 0, True)
      pData2(C_UNIT_SHORT_NAME) = pData(CG_UNIT_SHORT_NAME)
      pData2(C_MAKE_CODE) = pData(CG_MAKE_CODE)
      pData2(C_PART_CODE) = pData(CG_PART_CODE)
      pData2(C_PART_NAME) = pData(CG_PART_NAME)
      pData2(C_PART_ID) = pData(CG_PART_ID)
      pData2(C_MAKE_ID) = pData(CG_MAKE_ID)
      pData2(C_MAKE_NAME) = pData(CG_MAKE_NAME)
      pData2(C_UNIT_ID) = pData(CG_UNIT_ID)
      pData2(C_UNIT_CODE) = pData(CG_UNIT_CODE)
      pData2(C_PRICE_TOTAL) = Format_Number(pData(CG_TOTAL_PRICE), 2, True)
      Call mAgrd.Add(pData2())
   Next

   mGrdData.Rebind
   E7_GetTransPro = True
   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_GetTransPro")
   Err.Raise gErrhandler.LastErrNo, "E7_GetTransPro", gErrhandler.LastErrMsg
End Function

Private Function E7_GetF020(ByRef ErlngSout As Long) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim pData() As String
   Dim pData2(C_Column - 1) As String

   E7_GetF020 = False
   
   mServiceName = "E7_GetF020"
   
   mAgrd.Clear
   mGrdData.Rebind

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "F020_NO", Trim$(txtTranCrossNo.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not CallService(gSASc, "E7_GetF020", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))

   For i = LBound(mData()) To UBound(mData)
      mData(i) = ""
   Next i
   
   For i = 0 To lngRowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, lngSout, "RECORD", i), "|")
      If i = 0 Then
         mData(CH_F020_ID) = pData(C20_F020_ID)
         mData(CH_F020_DATE) = pData(C20_F020_DATE)
         mData(CH_F128_ID) = pData(C20_F128_ID)
         mData(CH_F128_NO) = pData(C20_F128_NO)
         mData(CH_F128_DATE) = pData(C20_F128_DATE)
         
         mData(CH_FROM_ORG_ID) = pData(C20_TO_ORG_ID)
         mData(CH_FROM_ORG_CODE) = pData(C20_TO_ORG_CODE)
         mData(CH_FROM_ORG_NAME) = pData(C20_TO_ORG_NAME)
         mData(CH_TO_ORG_ID) = pData(C20_FROM_ORG_ID)
         mData(CH_TO_ORG_CODE) = pData(C20_FROM_ORG_CODE)
         mData(CH_TO_ORG_NAME) = pData(C20_FROM_ORG_NAME)
         
         mData(CH_SUPPLIER_NAME) = pData(C20_SUPPLIER_NAME)
      End If
      'pData2(C_SEQ) = i + 1
      pData2(C_SEQ) = pData(C20_PART_ORDER)
      pData2(C_QUANTITY) = Format_Number(pData(C20_QUANTITY), 0, True)
      pData2(C_UNIT_SHORT_NAME) = pData(C20_UNIT_SHORT_NAME)
      pData2(C_MAKE_CODE) = pData(C20_MAKE_CODE)
      pData2(C_PART_CODE) = pData(C20_PART_CODE)
      pData2(C_PART_NAME) = pData(C20_PART_NAME)
      pData2(C_PRICE_TOTAL) = Format_Number(pData(C20_TOTAL_PRICE), 2, True)
      pData2(C_PART_ID) = pData(C20_PART_ID)
      pData2(C_MAKE_ID) = pData(C20_MAKE_ID)
      pData2(C_MAKE_NAME) = pData(C20_MAKE_NAME)
      pData2(C_UNIT_ID) = pData(C20_UNIT_ID)
      pData2(C_UNIT_CODE) = pData(C20_UNIT_CODE)
      
      Call mAgrd.Add(pData2)
   Next

   mGrdData.Rebind
   
   E7_GetF020 = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E7_GetF020")
   Err.Raise gErrhandler.LastErrNo, "E7_GetF020", gErrhandler.LastErrMsg
End Function

Private Sub SearchOrgTran()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   Dim tmpOrg As String
   If E7_GetTransPro(pErrCode) Then
      lost_focus_txtTranCrossNo = ""
      txtTranCrossNo.Text = mData(CH_F020_NO)
      lost_focus_txtTranCrossNo = Trim$(txtTranCrossNo.Text)
      txtTranCrossDate.Text = BCDate(UserDate(mData(CH_F020_DATE), True))
      txtOrder.Text = mData(CH_F128_NO)
      mskDate(0).Text = IIf(Len(mData(CH_DOC_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_DOC_DATE), True)))
      
      
      
      If Len(Trim$(mData(CH_FROM_ORG_CODE))) < 5 Then
         mOrg_Code = mData(CH_FROM_ORG_CODE) & "-" & gUser.Org_SubCode
      Else
         mOrg_Code = mData(CH_FROM_ORG_CODE)
      End If
      txtFromOrg.Text = mOrg_Code & " " & mData(CH_FROM_ORG_NAME)
      
      If mData(CH_FROM_ORG_NAME) = "" Then
         txtFromOrg.Text = ""
      End If
      
      If Len(Trim$(mData(CH_TO_ORG_CODE))) < 5 Then
         mOrg_Code = mData(CH_TO_ORG_CODE) & "-" & gUser.Org_SubCode
      Else
         mOrg_Code = mData(CH_TO_ORG_CODE)
      End If
      txtToOrg.Text = mOrg_Code & " " & mData(CH_TO_ORG_NAME)
      
      If mData(CH_TO_ORG_NAME) = "" Then
         txtToOrg.Text = ""
      End If
      
      txtRemark.Text = mData(CH_REMARK)
      ''txtOrder.Text = mData(CH_F020_NO)
      txtOrderDate.Text = IIf(Len(mData(CH_F128_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_F128_DATE), True)))
      txtEtcDoc.Text = mData(CH_REF_DOC_NO)
      mskDate(1).Text = IIf(Len(mData(CH_REF_DOC_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_REF_DOC_DATE), True)))
      txtSendDoc.Text = mData(CH_INV_DOC_NO)
      mskDate(2).Text = IIf(Len(mData(CH_INV_DOC_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_INV_DOC_DATE), True)))
      txtSeller.Text = mData(CH_SUPPLIER_NAME)
      txtCreateUser.Text = mData(CH_CREATE_USER)
      'txtCreateDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), True))
      txtCreateDate.Text = ThaiDate(mData(CH_CREATE_DATETIME))
      txtUpdateUser.Text = mData(CH_UPDATE_USER)
      'txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
      txtUpdateDate.Text = ThaiDate(mData(CH_UPDATE_DATETIME))
      
      '30/03/2548
      mskTRANS_DATE.Text = Date_TH_EX(mData(CH_TRANS_DATE))
      
      If mskTRANS_DATE.Text <> gConstMskDate Then
         txtRound.Text = mData(CH_PAYMENT_PERIOD)
         txtBUDGET_YEAR.Text = mData(CH_BUDGET_YEAR)
      Else
         txtRound.Text = ""
         txtBUDGET_YEAR.Text = ""
      End If
      '30/03/2548
      
      Call SetButton(Initial)
      mOld_Doc_no = Trim$(txtTranNo.Text)
   Else
      Call ClearField("txtTranNo")
      mOld_Doc_no = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchOrgTran")
   Err.Raise gErrhandler.LastErrNo, "SearchOrgTran", gErrhandler.LastErrMsg
   Resume
End Sub

Private Function Date_TH_EX(strTEMP As String) As String
On Error GoTo ErrHandle

   
   If Trim$(strTEMP) = "" Then
      Date_TH_EX = gConstMskDate
   Else
      Date_TH_EX = ThaiDate(strTEMP)
   End If

BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Date_TH_EX")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Function

Private Sub SearchTransPro()
On Error GoTo ErrHandle
   frmEMSS715.ServiceOption = "F"
   frmEMSS715.TranType = "O"
   frmEMSS715.show vbModal
   If Not frmEMSS715.Cancel Then
      lost_focus_txtTranNo = ""
      txtTranNo.Text = frmEMSS715.TranNo
      Call SearchOrgTran
      lost_focus_txtTranNo = Trim$(txtTranNo.Text)
      
      
   End If
   Unload frmEMSS715
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchTransPro")
   Err.Raise gErrhandler.LastErrNo, "SearchTransPro", gErrhandler.LastErrMsg
End Sub



Private Sub cmdTRANS_JOURNAL_DATETIME_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If

    Call ClickCalendar(mskTRANS_DATE)
   
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdTRANS_JOURNAL_DATETIME_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdUpdateStatus_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mStatus
      Case CONST_TRANS_FLAG_REC_OPEN
         mFlagEditForApprove = True
   
         Call SetButton(Edit)
         
         If mskTRANS_DATE.Enabled Then
            cmdTRANS_JOURNAL_DATETIME.SetFocus
         End If
         
      Case CONST_TRANS_FLAG_REC_NO
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการโอน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CancelTransPro Then
            GoTo BEFORE_EXIT
         End If
         
         Call SearchOrgTran
         Call SetButton(Initial)
         
   End Select
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUpdateStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView1_Click()
On Error GoTo ErrHandle
   Call SearchTransPro
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView2_Click()

'   frmEMSS128.Show vbModal
   
End Sub

Private Sub cmdView3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SearchP20
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView4_Click()
'Developer Modify
'   frmEMSS624.Show vbModal
   
End Sub


Private Sub cmdView7_Click()
'Developer Modify
'   frmEMSS627.Show vbModal
   
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE
   If mMode = Initial Then
      If txtTranNo.Enabled And txtTranNo.Visible Then
         mLock.UnlockUI
         txtTranNo.SetFocus
      End If
   End If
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
  
    
   Dim i As Integer
   Set mLock = New clsLockUI
   Set mAgrd = New CGrdArray
   Set mGrdData = New CGridEX
   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd)
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cmdTRANS_JOURNAL_DATETIME.Picture = LoadResPicture("CALENDAR", 0)
   
   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdView1.tag = "SEARCH"
   cmdUpdateStatus(0).tag = "APPROVE"
   cmdUpdateStatus(1).tag = "CANCEL-APPROVE"
   Call SetTagPermission(Me)
   Call InitForm_Style(Me, True, True)
   
   Call InitGrid
   
   SmartTab.AddMenu "รายละเอียดการโอนย้ายอะไหล่"
   SmartTab.AddMenu "ลงชื่อส่งมอบ"
   SmartTab.AddMenu "ลงชื่อตรวจรับ"
   SmartTab.ShowMenu
   SmartTab.Selected(0) = True
   
   cboAuditName.Clone = gCboOfficer
   cboAuditName.LockLevel = cbsOffice
   
   cboAccName.Clone = gCboOfficer
   cboAccName.LockLevel = cbsOffice
   
   cboSenderName.Clone = gCboOfficer
   cboSenderName.LockLevel = cbsOffice
   
   cboApprName.Clone = gCboOfficer
   cboApprName.LockLevel = cbsOffice
   
   cboHeadOffName.Clone = gCboOfficer
   cboHeadOffName.LockLevel = cbsOffice
   
   cboStoreName.Clone = gCboOfficer
   cboStoreName.LockLevel = cbsOffice
   
   cboHeadStoreName.Clone = gCboOfficer
   cboHeadStoreName.LockLevel = cbsOffice
   
   Call ClearField
   Call SetButton(Initial)
   lost_focus_txtTranNo = ""
   lost_focus_txtTranCrossNo = ""
   mOld_Doc_no = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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
   Call SetButton(Add)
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
   Select Case mMode
      Case Add
         Call ClearField
      Case Edit
         If Len(mOldTranNo) = 0 Then
            Call ClearField
         Else
            txtTranNo.Text = mOldTranNo
            Call SearchOrgTran
         End If
   End Select
   Call SetButton(Initial)
   
   mFlagEditForApprove = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mFlagEditForApprove = False
   
   Call SetButton(Edit)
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

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   Validate = False
   
   If Len(txtTranNo.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTranNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTranNo.Enabled Then
         txtTranNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(mskDate(0), "วันที่บันทึก", True) Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mFlagEditForApprove Then
      If Not Validate_Date(mskTRANS_DATE.Text, True, , "วันที่โอน") Then
            Me.Enabled = True
            If mskTRANS_DATE.Enabled Then
               mskTRANS_DATE.SetFocus
            End If
            GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtEtcDoc.Text)) > 0 Then
      If mskDate(1).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "วันที่เอกสารอื่น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      ElseIf Not Validate_Date_MaskEd(mskDate(1), "วันที่เอกสารอื่น", True) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If mskDate(1).Text <> gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "เอกสารอื่นเลขที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEtcDoc.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Len(Trim$(txtSendDoc.Text)) > 0 Then
      If mskDate(2).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ใบส่งของผู้ขาย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(2).SetFocus
         GoTo BEFORE_EXIT
      ElseIf Not Validate_Date_MaskEd(mskDate(2), "วันที่ใบส่งของผู้ขาย", True) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If mskDate(2).Text <> gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ใบส่งของผู้ขาย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtSendDoc.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้ตรวจทาน
   If GetLenght(cboAuditName.Text) > 0 Or GetLenght(txtAuditPosition.Text) > 0 Then
      If GetLenght(cboAuditName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้ตรวจทาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If cboAuditName.Enabled Then
            cboAuditName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtAuditPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจทาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If txtAuditPosition.Enabled Then
            txtAuditPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(3), "วันที่ลงชื่อผู้ตรวจทาน", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskTRANS_DATE.Text <> gConstMskDate And mskDate(3).Text <> gConstMskDate Then
      If DateCompare(mskTRANS_DATE, mskDate(3)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้ตรวจทาน", "วันที่ลงชื่อผู้ตรวจทานต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(3).Enabled And mskDate(3).Visible Then
            mskDate(3).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้ลงบัญชีจ่าย
   If GetLenght(cboAccName.Text) > 0 Or GetLenght(txtAccPosition.Text) > 0 Then
      If GetLenght(cboAccName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้ลงบัญชีจ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If cboAccName.Enabled Then
            cboAccName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtAccPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ลงบัญชีจ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If txtAccPosition.Enabled Then
            txtAccPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(4), "วันที่ลงชื่อผู้ลงบัญชีจ่าย", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskTRANS_DATE.Text <> gConstMskDate And mskDate(4).Text <> gConstMskDate Then
      If DateCompare(mskTRANS_DATE, mskDate(4)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้ลงบัญชีจ่าย", "วันที่ลงชื่อผู้ลงบัญชีจ่ายต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(4).Enabled And mskDate(4).Visible Then
            mskDate(4).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้ส่งมอบ
   If GetLenght(cboSenderName.Text) > 0 Or GetLenght(txtSenderPosition.Text) > 0 Then
      If GetLenght(cboSenderName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้ส่งมอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If cboSenderName.Enabled Then
            cboSenderName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtSenderPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้ส่งมอบ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If txtSenderPosition.Enabled Then
            txtSenderPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(5), "วันที่ลงชื่อผู้ส่งมอบ", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskTRANS_DATE.Text <> gConstMskDate And mskDate(5).Text <> gConstMskDate Then
      If DateCompare(mskTRANS_DATE, mskDate(5)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้ส่งมอบ", "วันที่ลงชื่อผู้ส่งมอบต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(5).Enabled And mskDate(5).Visible Then
            mskDate(5).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'ผู้อนุมัติ
   If GetLenght(cboApprName.Text) > 0 Or GetLenght(txtApprPosition.Text) > 0 Then
      If GetLenght(cboApprName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If cboApprName.Enabled Then
            cboApprName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtApprPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งผู้อนุมัติ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If txtApprPosition.Enabled Then
            txtApprPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(6), "วันที่ลงชื่อผู้อนุมัติ", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskTRANS_DATE.Text <> gConstMskDate And mskDate(6).Text <> gConstMskDate Then
      If DateCompare(mskTRANS_DATE, mskDate(6)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้อนุมัติ", "วันที่ลงชื่อผู้อนุมัติต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(6).Enabled And mskDate(6).Visible Then
            mskDate(6).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'หัวหน้าหน่วยงาน
   If GetLenght(cboHeadOffName.Text) > 0 Or GetLenght(txtHeadOffPosition.Text) > 0 Then
      If GetLenght(cboHeadOffName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อหัวหน้าหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If cboHeadOffName.Enabled Then
            cboHeadOffName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtHeadOffPosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งหัวหน้าหน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If txtHeadOffPosition.Enabled Then
            txtHeadOffPosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(7), "วันที่ลงชื่อหัวหน้าหน่วยงาน", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskTRANS_DATE.Text <> gConstMskDate And mskDate(7).Text <> gConstMskDate Then
      If DateCompare(mskTRANS_DATE, mskDate(7)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อหัวหน้าหน่วยงาน", "วันที่ลงชื่อหัวหน้าหน่วยงานต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(7).Enabled And mskDate(7).Visible Then
            mskDate(7).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'เจ้าหน้าที่พัสดุ
   If GetLenght(cboStoreName.Text) > 0 Or GetLenght(txtStorePosition.Text) > 0 Then
      If GetLenght(cboStoreName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อเจ้าหน้าที่พัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If cboStoreName.Enabled Then
            cboStoreName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtStorePosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งเจ้าหน้าที่พัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If txtStorePosition.Enabled Then
            txtStorePosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(8), "วันที่ลงชื่อเจ้าหน้าที่พัสดุ", False, 2) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskTRANS_DATE.Text <> gConstMskDate And mskDate(8).Text <> gConstMskDate Then
      If DateCompare(mskTRANS_DATE, mskDate(8)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อเจ้าหน้าที่พัสดุ", "วันที่ลงชื่อเจ้าหน้าที่พัสดุต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If mskDate(8).Enabled And mskDate(8).Visible Then
            mskDate(8).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   'หัวหน้าพัสดุ
   If GetLenght(cboHeadStoreName.Text) > 0 Or GetLenght(txtHeadStorePosition.Text) > 0 Then
      If GetLenght(cboHeadStoreName.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ชื่อหัวหน้าพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If cboHeadStoreName.Enabled Then
            cboHeadStoreName.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If GetLenght(txtHeadStorePosition.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "ตำแหน่งหัวหน้าพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If txtHeadStorePosition.Enabled Then
            txtHeadStorePosition.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateMaskedDate(mskDate(9), "วันที่ลงชื่อหัวหน้าพัสดุ", False, 2) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskTRANS_DATE.Text <> gConstMskDate And mskDate(9).Text <> gConstMskDate Then
      If DateCompare(mskTRANS_DATE, mskDate(9)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อหัวหน้าพัสดุ", "วันที่ลงชื่อหัวหน้าพัสดุต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If mskDate(9).Enabled And mskDate(9).Visible Then
            mskDate(9).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   Set cls = New clsValidateCboOfficer
   Call cls.AddCombo(cboAuditName)
   Call cls.AddCombo(cboAccName)
   Call cls.AddCombo(cboSenderName)
   Call cls.AddCombo(cboApprName)
   Call cls.AddCombo(cboHeadOffName)
   Call cls.AddCombo(cboStoreName)
   Call cls.AddCombo(cboHeadStoreName)
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   Validate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function E7_InsTransPro(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim lngSin As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim tmpStatus As String
Dim pData() As String
Dim pData2(C_Column - 1) As String
Dim i As Long
Dim blnCondition As Boolean
   E7_InsTransPro = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtTranNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", Left(DateDMY2YMD(mskDate(0).Text), 10)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "TO_ORG_ID", mData(CH_TO_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F020_ID", mData(CH_F020_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F128_ID", mData(CH_F128_ID)) Then GoTo BEFORE_EXIT
   If Len(Trim$(txtEtcDoc.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "REF_DOC_NO", txtEtcDoc.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "REF_DOC_DATE", Left(DateDMY2YMD(mskDate(1).Text), 10)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtSendDoc.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "INV_DOC_NO", txtSendDoc.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "INV_DOC_DATE", Left(DateDMY2YMD(mskDate(2).Text), 10)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtSeller.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "SUPPLIER_NAME", txtSeller.Text) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtRemark.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "REMARK", txtRemark.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(8).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(9).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(7).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Trim$(mskTRANS_DATE.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", Left(DateDMY2YMD(mskTRANS_DATE.Text), 10)) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", "") Then GoTo BEFORE_EXIT
   End If
   
   mServiceName = "E7_InsTransPro"
   
   If Not CallService(gSASc, mServiceName, lngSin, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   
'   mData(CH_TRANS_ID) = gSASc.SASDGetValue(rcode, "TRANS_ID")
'   mData(CH_DOC_NO) = gSASc.SASDGetValue(rcode, "DOC_NO")
'   mData(CH_DOC_DATE) = gSASc.SASDGetValue(rcode, "DOC_DATE")
'   mData(CH_PAYMENT_PERIOD) = gSASc.SASDGetValue(rcode, "PAYMENT_PERIOD")
'   mData(CH_F020_ID) = gSASc.SASDGetValue(rcode, "F020_ID")
'   mData(CH_F020_NO) = gSASc.SASDGetValue(rcode, "F020_NO")
'   mData(CH_F020_DATE) = gSASc.SASDGetValue(rcode, "F020_DATE")
'   mData(CH_F128_ID) = gSASc.SASDGetValue(rcode, "F128_ID")
'   mData(CH_F128_NO) = gSASc.SASDGetValue(rcode, "F128_NO")
'   mData(CH_F128_DATE) = gSASc.SASDGetValue(rcode, "F128_DATE")
'   mData(CH_REF_DOC_NO) = gSASc.SASDGetValue(rcode, "REF_DOC_NO")
'   mData(CH_REF_DOC_DATE) = gSASc.SASDGetValue(rcode, "REF_DOC_DATE")
'   mData(CH_INV_DOC_NO) = gSASc.SASDGetValue(rcode, "INV_DOC_NO")
'   mData(CH_INV_DOC_DATE) = gSASc.SASDGetValue(rcode, "INV_DOC_DATE")
'   mData(CH_SUPPLIER_NAME) = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
'   mData(CH_REMARK) = gSASc.SASDGetValue(rcode, "REMARK")
'   mData(CH_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER")
'   mData(CH_CREATE_DATETIME) = gSASc.SASDGetValue(rcode, "CREATE_DATETIME")
'   mData(CH_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER")
'   mData(CH_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")
'   mData(CH_FROM_ORG_ID) = gSASc.SASDGetValue(rcode, "FROM_ORG_ID")
'   mData(CH_FROM_ORG_CODE) = gSASc.SASDGetValue(rcode, "FROM_ORG_CODE")
'   mData(CH_FROM_ORG_NAME) = gSASc.SASDGetValue(rcode, "FROM_ORG_NAME")
'   mData(CH_TO_ORG_ID) = gSASc.SASDGetValue(rcode, "TO_ORG_ID")
'   mData(CH_TO_ORG_CODE) = gSASc.SASDGetValue(rcode, "TO_ORG_CODE")
'   mData(CH_TO_ORG_NAME) = gSASc.SASDGetValue(rcode, "TO_ORG_NAME")
'
'   txtTranCrossNo.Text = mData(CH_F020_NO)
'   txtTranCrossDate.Text = BCDate(UserDate(mData(CH_F020_DATE), True))
'   txtOrder.Text = mData(CH_F128_NO)
'   mskDate(0).Text = IIf(Len(mData(CH_DOC_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_DOC_DATE), True)))
'
'
'   txtBUDGET_YEAR.Text = CStr(GetBudgetYear(mskDate(0).Text))
'
'   If Len(Trim$(mData(CH_FROM_ORG_CODE))) < 5 Then
'      mOrg_Code = mData(CH_FROM_ORG_CODE) & "-" & gUser.Org_SubCode
'   Else
'      mOrg_Code = mData(CH_FROM_ORG_CODE)
'   End If
'   txtFromOrg.Text = mOrg_Code & " " & mData(CH_FROM_ORG_NAME)
'
'   If Len(Trim$(mData(CH_TO_ORG_CODE))) < 5 Then
'      mOrg_Code = mData(CH_TO_ORG_CODE) & "-" & gUser.Org_SubCode
'   Else
'      mOrg_Code = mData(CH_TO_ORG_CODE)
'   End If
'   txtToOrg.Text = mOrg_Code & " " & mData(CH_TO_ORG_NAME)
'
'   txtRemark.Text = mData(CH_REMARK)
'   ''txtOrder.Text = mData(CH_F020_NO)
'   txtOrderDate.Text = IIf(Len(mData(CH_F020_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_F020_DATE), True)))
'   txtEtcDoc.Text = mData(CH_REF_DOC_NO)
'   mskDate(1).Text = IIf(Len(mData(CH_REF_DOC_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_REF_DOC_DATE), True)))
'   txtSendDoc.Text = mData(CH_INV_DOC_NO)
'   mskDate(2).Text = IIf(Len(mData(CH_INV_DOC_DATE)) = 0, gConstMskDate, BCDate(UserDate(mData(CH_INV_DOC_DATE), True)))
'   txtSeller.Text = mData(CH_SUPPLIER_NAME)
'
''   txtCreateUser.Text = mData(CH_CREATE_USER)
''   txtCreateDate.Text = BCDate(UserDate(mData(CH_CREATE_DATETIME), True))
''   txtUpdateUser.Text = mData(CH_UPDATE_USER)
''   txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), True))
'
'   txtCreateUser.Text = mData(CH_CREATE_USER)
'   txtCreateDate.Text = ThaiDate(mData(CH_CREATE_DATETIME))
'   txtUpdateUser.Text = mData(CH_UPDATE_USER)
'   txtUpdateDate.Text = ThaiDate(mData(CH_UPDATE_DATETIME))
'
'   txtRound.Text = GetPeriod_FromDate(mskTRANS_DATE.Text)
'
'   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
'   Rowcount = val(sData)
'
'   mAgrd.Clear
'   For i = 0 To Rowcount - 1
'      pData = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
'      pData2(C_SEQ) = i + 1
'      pData2(C_QUANTITY) = Format_Number(pData(CG_QUANTITY), 0, True)
'      pData2(C_UNIT_SHORT_NAME) = pData(CG_UNIT_SHORT_NAME)
'      pData2(C_MAKE_CODE) = pData(CG_MAKE_CODE)
'      pData2(C_PART_CODE) = pData(CG_PART_CODE)
'      pData2(C_PART_NAME) = pData(CG_PART_NAME)
'      pData2(C_PART_ID) = pData(CG_PART_ID)
'      pData2(C_MAKE_ID) = pData(CG_MAKE_ID)
'      pData2(C_MAKE_NAME) = pData(CG_MAKE_NAME)
'      pData2(C_UNIT_ID) = pData(CG_UNIT_ID)
'      pData2(C_UNIT_CODE) = pData(CG_UNIT_CODE)
'      pData2(C_PRICE_TOTAL) = Format_Number(pData(CG_TOTAL_PRICE), 2, True)
'      Call mAgrd.Add(pData2())
'   Next
'
'   mGrdData.Rebind
   
   E7_InsTransPro = True

BEFORE_EXIT:
   Call SASDFree(gSASc, lngSin)
   Exit Function
ErrHandle:
   Call SASDFree(gSASc, lngSin)
   Call gErrhandler.LogError(MODULE_NAME, "E7_InsTransPro")
   Err.Raise gErrhandler.LastErrNo, "E7_InsTransPro", gErrhandler.LastErrMsg
End Function

Private Function E7_UpdTransPro(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim lngSin As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim blnCondition As Boolean
   E7_UpdTransPro = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc

   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F128_ID", mData(CH_F128_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mData(CH_FROM_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtTranNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Len(Trim$(txtEtcDoc.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "REF_DOC_NO", txtEtcDoc.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "REF_DOC_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtSendDoc.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "INV_DOC_NO", txtSendDoc.Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, lngSin, "INV_DOC_DATE", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtRemark.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "REMARK", txtRemark.Text) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(8).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(9).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(7).Text)) Then
      GoTo BEFORE_EXIT:
   End If
      
   '30/03/2548
   If Trim$(mskTRANS_DATE.Text) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", Left(DateDMY2YMD(mskTRANS_DATE.Text), 10)) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", "") Then GoTo BEFORE_EXIT
   End If
   '30/03/2548
      
   mServiceName = "E7_UpdTransPro"
   
'   rcode = gSASc.CallService(mServiceName, lngSin, CALL_SERVICE_TIMEOUT_TRANSECTION)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
''   End If
   If Not CallService(gSASc, "E7_UpdTransPro", lngSin, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   mData(CH_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   mData(CH_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")
   
'   txtUpdateUser.Text = mData(CH_UPDATE_USER)
'   txtUpdateDate.Text = BCDate(UserDate(mData(CH_UPDATE_DATETIME), False))
         
   txtUpdateUser.Text = mData(CH_UPDATE_USER)
   txtUpdateDate.Text = ThaiDate(mData(CH_UPDATE_DATETIME))
   
   E7_UpdTransPro = True
   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_UpdTransPro")
   Err.Raise gErrhandler.LastErrNo, "E7_UpdTransPro", gErrhandler.LastErrMsg
End Function

Private Function E7_DelTransPro(ByRef ErlngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim lngSout As Long
Dim lngSin As Long
Dim sData As String
Dim sCode As String, sName As String
Dim blnCondition As Boolean
Dim pMsgThai As String
Dim pMsg As String
Dim pCode As Long

   E7_DelTransPro = False
   sCode = Trim$(txtTranNo.Text)
   blnCondition = False
   lngSin = gSASc.SASDAlloc

   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mData(CH_FROM_ORG_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
      
   mServiceName = "E7_DelTransOrg"
   
'   lngSout = gSASc.CallService(mServiceName, lngSin, CALL_SERVICE_TIMEOUT_TRANSECTION)
'   If lngSout <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   E7_DelTransPro = True
   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E7_DelTransPro")
   Err.Raise gErrhandler.LastErrNo, "E7_DelTransPro", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   
   If Not Validate Then
      GoTo BEFORE_EXIT
   End If
      
   Select Case mMode
      Case Add
         If Not E7_InsTransPro(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
      Case Edit
         If Not mFlagEditForApprove Then
            If Not E7_UpdTransPro(pErrCode) Then
               GoTo BEFORE_EXIT
            End If
         Else
            If Not ApproveTransPro Then
               GoTo BEFORE_EXIT
            End If
            
            mFlagEditForApprove = False
         End If
   End Select
   Call SearchOrgTran
   Call SetButton(Initial)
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

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   mMode = p_iActMode
   mOldTranNo = ""
    Select Case p_iActMode
        Case Initial
            txtTranNo.Enabled = True
            mskDate(0).Enabled = False
            cmdDate(0).Enabled = False
            '30/03/2548
            cmdTRANS_JOURNAL_DATETIME.Enabled = False
            mskTRANS_DATE.Enabled = False
            '30/03/2548
            txtTranCrossNo.Enabled = False
            cmdView3.Enabled = False
            txtTranCrossDate.Enabled = False
            txtOrder.Enabled = False
            txtOrderDate.Enabled = False
            txtEtcDoc.Enabled = False
            mskDate(1).Enabled = False
            cmdDate(1).Enabled = False
            txtSendDoc.Enabled = False
            mskDate(2).Enabled = False
            cmdDate(2).Enabled = False
            txtRemark.Enabled = False
            txtSeller.Enabled = False
            grdData.Enabled = True
            
            cmdSearchF20.Enabled = False
            cmdView3.Enabled = False
            cmdView1.Enabled = True
            
            cmdAdd.Enabled = True
            cmdEdit.Enabled = True
            cmdDelete.Enabled = True
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdSearchF20.Visible = False
            cmdView3.Visible = True
            
            cmdAdd.Visible = True
            If Len(txtTranCrossNo.Text) > 0 Then
               cmdEdit.Visible = True
               cmdDelete.Visible = True
               cmdPrint.Visible = True
            Else
               cmdEdit.Visible = False
               cmdDelete.Visible = False
               cmdPrint.Visible = False
            End If
            cmdSearch.Visible = True
            
            cmdCancel.Visible = False
            cmdSave.Visible = False
            cmdExit.Visible = True
            
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
            cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
            cmdView1.Enabled = cBoolTag(cmdSearch.tag)
            
            cboAuditName.Enabled = False
            txtAuditPosition.Enabled = False
            mskDate(3).Enabled = False
            cmdDate(3).Enabled = False
            cboAccName.Enabled = False
            txtAccPosition.Enabled = False
            mskDate(4).Enabled = False
            cmdDate(4).Enabled = False
            cboSenderName.Enabled = False
            txtSenderPosition.Enabled = False
            mskDate(5).Enabled = False
            cmdDate(5).Enabled = False
            cboApprName.Enabled = False
            txtApprPosition.Enabled = False
            mskDate(6).Enabled = False
            cmdDate(6).Enabled = False
            cboHeadOffName.Enabled = False
            txtHeadOffPosition.Enabled = False
            mskDate(7).Enabled = False
            cmdDate(7).Enabled = False
            cboStoreName.Enabled = False
            txtStorePosition.Enabled = False
            mskDate(8).Enabled = False
            cmdDate(8).Enabled = False
            cboHeadStoreName.Enabled = False
            txtHeadStorePosition.Enabled = False
            mskDate(9).Enabled = False
            cmdDate(9).Enabled = False
            
            Call SetMode(Me, IIf(Len(txtTranCrossNo.Text) > 0, Ready, Initial))
            
            Select Case mStatus
               Case CONST_TRANS_FLAG_REC_OPEN
                  cmdUpdateStatus(0).Visible = True
                  cmdUpdateStatus(1).Visible = False
                  cmdUpdateStatus(0).Enabled = cBoolTag(cmdUpdateStatus(0).tag)
                  
                  cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
                  cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
                  
               Case CONST_TRANS_FLAG_REC_NO
                  cmdUpdateStatus(0).Visible = False
                  cmdUpdateStatus(1).Visible = True
                  cmdUpdateStatus(1).Enabled = cBoolTag(cmdUpdateStatus(1).tag)
                  
                  cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
                  cmdDelete.Enabled = False
                  
               Case CONST_TRANS_FLAG_REC_YES
                  cmdUpdateStatus(0).Visible = True
                  cmdUpdateStatus(1).Visible = False
                  cmdUpdateStatus(0).Enabled = False
                  
                  cmdEdit.Enabled = False
                  cmdDelete.Enabled = False
                  
                  
               Case ""
                  cmdUpdateStatus(0).Visible = False
                  cmdUpdateStatus(1).Visible = False
                  
            End Select
            
            Label1.ForeColor = CONST_TEXT_BLACK
            
        Case Add
            txtTranNo.Enabled = False
            txtTranCrossNo.Enabled = True
            txtTranCrossNo.Locked = False
             
            cmdSearchF20.Enabled = True
            cmdView3.Enabled = True
            cmdView1.Enabled = False
            mskTRANS_DATE.Enabled = False
            cmdTRANS_JOURNAL_DATETIME.Enabled = False
                        
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdSearchF20.Visible = True
            cmdView3.Visible = True
            
            cmdAdd.Visible = True
            cmdEdit.Visible = False
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            txtSeller.Enabled = False
            
            mskTRANS_DATE.Enabled = False
            cmdTRANS_JOURNAL_DATETIME.Enabled = False
            
            cboAuditName.Enabled = True
            txtAuditPosition.Enabled = True
            mskDate(3).Enabled = True
            cmdDate(3).Enabled = True
            cboAccName.Enabled = True
            txtAccPosition.Enabled = True
            mskDate(4).Enabled = True
            cmdDate(4).Enabled = True
            cboSenderName.Enabled = True
            txtSenderPosition.Enabled = True
            mskDate(5).Enabled = True
            cmdDate(5).Enabled = True
            cboApprName.Enabled = True
            txtApprPosition.Enabled = True
            mskDate(6).Enabled = True
            cmdDate(6).Enabled = True
            cboHeadOffName.Enabled = True
            txtHeadOffPosition.Enabled = True
            mskDate(7).Enabled = True
            cmdDate(7).Enabled = True
            cboStoreName.Enabled = True
            txtStorePosition.Enabled = True
            mskDate(8).Enabled = True
            cmdDate(8).Enabled = True
            cboHeadStoreName.Enabled = True
            txtHeadStorePosition.Enabled = True
            mskDate(9).Enabled = True
            cmdDate(9).Enabled = True
            
            cmdUpdateStatus(0).Visible = False
            cmdUpdateStatus(1).Visible = False
            
            Label1.ForeColor = CONST_TEXT_BLACK
            
            ClearField
        
        Case Edit
            mOldTranNo = Trim$(txtTranNo.Text)
            cmdAdd.Enabled = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAdd.Visible = False
            cmdEdit.Visible = True
            cmdDelete.Visible = False
            cmdSearch.Visible = False
            cmdPrint.Visible = False
            cmdCancel.Visible = True
            cmdSave.Visible = True
            cmdExit.Visible = False
            
            If Not mFlagEditForApprove Then
               txtTranNo.Enabled = True
               cmdView1.Enabled = False
               txtTranCrossNo.Enabled = False
               cmdView3.Enabled = False
               
               mskDate(0).Enabled = True
               cmdDate(0).Enabled = True
               
               cmdTRANS_JOURNAL_DATETIME.Enabled = False
               mskTRANS_DATE.Enabled = False
               
               txtRemark.Enabled = True
               txtEtcDoc.Enabled = True
               mskDate(1).Enabled = True
               cmdDate(1).Enabled = True
               txtSendDoc.Enabled = True
               mskDate(2).Enabled = True
               cmdDate(2).Enabled = True
               txtSeller.Enabled = False
               
               cboAuditName.Enabled = True
               txtAuditPosition.Enabled = True
               mskDate(3).Enabled = True
               cmdDate(3).Enabled = True
               cboAccName.Enabled = True
               txtAccPosition.Enabled = True
               mskDate(4).Enabled = True
               cmdDate(4).Enabled = True
               cboSenderName.Enabled = True
               txtSenderPosition.Enabled = True
               mskDate(5).Enabled = True
               cmdDate(5).Enabled = True
               cboApprName.Enabled = True
               txtApprPosition.Enabled = True
               mskDate(6).Enabled = True
               cmdDate(6).Enabled = True
               cboHeadOffName.Enabled = True
               txtHeadOffPosition.Enabled = True
               mskDate(7).Enabled = True
               cmdDate(7).Enabled = True
               cboStoreName.Enabled = True
               txtStorePosition.Enabled = True
               mskDate(8).Enabled = True
               cmdDate(8).Enabled = True
               cboHeadStoreName.Enabled = True
               txtHeadStorePosition.Enabled = True
               mskDate(9).Enabled = True
               cmdDate(9).Enabled = True
               
               cmdUpdateStatus(0).Visible = False
               cmdUpdateStatus(1).Visible = False
               
               Label1.ForeColor = CONST_TEXT_BLACK
            
            Else
               cmdEdit.Visible = False
               cmdUpdateStatus(0).Visible = True
               cmdUpdateStatus(0).Enabled = False
               cmdUpdateStatus(1).Visible = False
               
               Label1.ForeColor = CONST_TEXT_BLUE
               cmdTRANS_JOURNAL_DATETIME.Enabled = True
               mskTRANS_DATE.Enabled = True
            End If
         
        Case Ready
            cmdAdd.Visible = True
            cmdEdit.Visible = True
            cmdDelete.Visible = True
            cmdSearch.Visible = True
            cmdPrint.Visible = True
            
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
            cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
            cmdView1.Enabled = cBoolTag(cmdSearch.tag)
            
            cboAuditName.Enabled = False
            txtAuditPosition.Enabled = False
            mskDate(3).Enabled = False
            cmdDate(3).Enabled = False
            cboAccName.Enabled = False
            txtAccPosition.Enabled = False
            mskDate(4).Enabled = False
            cmdDate(4).Enabled = False
            cboSenderName.Enabled = False
            txtSenderPosition.Enabled = False
            mskDate(5).Enabled = False
            cmdDate(5).Enabled = False
            cboApprName.Enabled = False
            txtApprPosition.Enabled = False
            mskDate(6).Enabled = False
            cmdDate(6).Enabled = False
            cboHeadOffName.Enabled = False
            txtHeadOffPosition.Enabled = False
            mskDate(7).Enabled = False
            cmdDate(7).Enabled = False
            cboStoreName.Enabled = False
            txtStorePosition.Enabled = False
            mskDate(8).Enabled = False
            cmdDate(8).Enabled = False
            cboHeadStoreName.Enabled = False
            txtHeadStorePosition.Enabled = False
            mskDate(9).Enabled = False
            cmdDate(9).Enabled = False
            
            cmdUpdateStatus(0).Visible = True
            cmdUpdateStatus(1).Visible = False
            
            Label1.ForeColor = CONST_TEXT_BLACK
            
        Case Else
            MsgBox "NO CASE"

   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
End Sub

Private Sub ClearField(Optional ByVal exceptControl As String = "")
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> exceptControl Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   lblStatus.Caption = "สถานะ -"
   mStatus = ""
   
   mAgrd.Clear
   mGrdData.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mAgrd = Nothing
   Set mGrdData = Nothing
   Set frmEMSS716 = Nothing
   frmMainMenu.show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
Dim i As Long
''Dim strTEMP As String
''   If index = 0 Then
''      If mskDATE(0).Text <> gConstMskDate And InStr((mskDATE(0).Text), "_") = 0 Then
''         txtRound.Text = GetPeriod_FromDate(mskDATE(0).Text)
''         strTEMP = CStr(GetBudgetYear(mskDATE(0).Text))
''         txtBUDGET_YEAR.Text = strTEMP
''      Else
''         txtRound.Text = ""
''         txtBUDGET_YEAR.Text = ""
''      End If
''   End If
   If Index = 0 Then
      If mskDate(0).Text <> gConstMskDate Then
         mLock.UnlockUI
         Call SetHighLightMaskEdBox(mskDate(0))
      End If
   ElseIf Index = MSKDATE_INDEX_AUDIT_NAME Then
      If Not Validate_Date(mskDate(Index).Text, , , , False, False) Then
         GoTo BEFORE_EXIT
      Else
         For i = MSKDATE_INDEX_ACCNAME To MSKDATE_INDEX_HEADSTORE_NAME
            Select Case i
               Case MSKDATE_INDEX_ACCNAME
                  If cboAccName.Text = "" Then GoTo CONTINUE
               Case MSKDATE_INDEX_APPR_NAME
                  If cboApprName.Text = "" Then GoTo CONTINUE
               Case MSKDATE_INDEX_AUDIT_NAME
                  If cboAuditName.Text = "" Then GoTo CONTINUE
               Case MSKDATE_INDEX_HEADOFF_NAME
                  If cboHeadOffName.Text = "" Then GoTo CONTINUE
               Case MSKDATE_INDEX_HEADSTORE_NAME
                  If cboHeadStoreName.Text = "" Then GoTo CONTINUE
               Case MSKDATE_INDEX_SENDER_NAME
                  If cboSenderName.Text = "" Then GoTo CONTINUE
               Case MSKDATE_INDEX_STORE_NAME
                  If cboStoreName.Text = "" Then GoTo CONTINUE
            End Select
         
            If mskDate(i).Text = gConstMskDate Then
               mskDate(i).Text = mskDate(Index).Text
            End If
CONTINUE:
         Next i
      End If
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDATE_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If mskTRANS_DATE.Text <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskTRANS_DATE)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub mskTRANS_DATE_Change()
On Error GoTo ErrHandle
   
   If Not Validate_Date(mskTRANS_DATE.Text, True, , , False, False) Then
      txtRound.Text = ""
      txtBUDGET_YEAR.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtRound.Text = GetPeriod(mskTRANS_DATE.Text)
   txtBUDGET_YEAR.Text = GetBudgetYear(mskTRANS_DATE.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskTRANS_DATE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         fraTab(0).Visible = True
         fraTab(1).Visible = False
         fraTab(2).Visible = False
      Case 1
         fraTab(0).Visible = False
         fraTab(1).Visible = True
         fraTab(2).Visible = False
      Case 2
         fraTab(0).Visible = False
         fraTab(1).Visible = False
         fraTab(2).Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTranCrossNo_Change()
On Error GoTo ErrHandle

   If lost_focus_txtTranCrossNo <> "" Then
         lost_focus_txtTranCrossNo = ""
         Call ClearField("txtTranNo")
         txtTranNo.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTranCrossNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTranCrossNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim pErrCode As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If mMode = Add Then
         If Len(txtTranCrossNo.Text) = 0 Then
            Call MsgBox(GetMsg(Missing_Data, lblTranCross.Caption))
            GoTo BEFORE_EXIT
         End If
         
         If E7_GetF020(pErrCode) Then
            txtTranNo.Enabled = True
            mskDate(0).Enabled = True
            cmdDate(0).Enabled = True
            
            '30/03/2548
            cmdTRANS_JOURNAL_DATETIME.Enabled = True
            mskTRANS_DATE.Enabled = True
            '30/03/2548
            
            If Len(Trim$(mData(CH_FROM_ORG_CODE))) < 5 Then
               mOrg_Code = mData(CH_FROM_ORG_CODE) & "-" & gUser.Org_SubCode
            Else
               mOrg_Code = mData(CH_FROM_ORG_CODE)
            End If
            txtFromOrg.Text = mOrg_Code & " " & mData(CH_FROM_ORG_NAME)
            
            If Len(Trim$(mData(CH_TO_ORG_CODE))) < 5 Then
               mOrg_Code = mData(CH_TO_ORG_CODE) & "-" & gUser.Org_SubCode
            Else
               mOrg_Code = mData(CH_TO_ORG_CODE)
            End If
            txtToOrg.Text = mOrg_Code & " " & mData(CH_TO_ORG_NAME)
            
            txtRemark.Enabled = True
            txtOrder.Text = mData(CH_F128_NO)
            txtOrderDate.Text = BCDate(UserDate(mData(CH_F128_DATE), True))
            txtEtcDoc.Enabled = True
            mskDate(1).Enabled = True
            cmdDate(1).Enabled = True
            txtSendDoc.Enabled = True
            mskDate(2).Enabled = True
            cmdDate(2).Enabled = True
            txtSeller.Enabled = True
            txtSeller.Text = mData(CH_SUPPLIER_NAME)
            txtSeller.Enabled = False
            
            lost_focus_txtTranCrossNo = Trim$(txtTranCrossNo.Text)
            
         End If
         
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTranCrossNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTranNo_Change()
On Error GoTo ErrHandle
   If txtTranNo.Enabled Then
      If mMode = Initial Or mMode = Ready Then
         lost_focus_txtTranNo = ""
         mOld_Doc_no = ""
         Call ClearField("txtTranNo")
         mMode = Initial
         Call SetButton(Initial)
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTranNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTranNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Not CheckKeyDown_Permission(cmdSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
   
      If mMode = Initial Then
         If Len(txtTranNo.Text) = 0 Then
            Call MsgBox(GetMsg(Missing_Data, lblTranNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         End If
            If Trim$(mOld_Doc_no) <> Trim$(txtTranNo.Text) Then
               Call SearchOrgTran
            End If
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTranNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function GetPeriod_FromData(pData As String) As String
On Error GoTo ErrHandle
Dim lngTemp As Long
   
 If pData <> "" And pData <> gConstMskDate Then
   If gCurrBudgetEquipType = gBudgetType.Gov_Code Then
      If pData > 12 Then
         GetPeriod_FromData = "24"
      Else
         GetPeriod_FromData = "12"
      End If
   ElseIf gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
      If pData > 12 Then
         GetPeriod_FromData = "24"
      Else
         GetPeriod_FromData = "12"
      End If
   End If
 End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPeriod_FromDate")
   Err.Raise gErrhandler.LastErrNo, "GetPeriod", gErrhandler.LastErrMsg
End Function

Private Function GetPeriod_FromDate(pData As String) As String
On Error GoTo ErrHandle
Dim lngTemp As Long

   If Trim$(pData) = "" Then
      GetPeriod_FromDate = ""
      GoTo BEFORE_EXIT
   End If
   
'''   lngTemp = GetPeriod(pData)
'''
'''   If gCurrBudgetEquipType = gBudgetType.Gov_Code Then
'''      If lngTemp > 12 Then
'''         GetPeriod_FromDate = "24"
'''         GoTo BEFORE_EXIT
'''      Else
'''         GetPeriod_FromDate = "12"
'''         GoTo BEFORE_EXIT
'''      End If
'''   ElseIf gCurrBudgetEquipType = gBudgetType.NonGov_Code Then
'''      If lngTemp > 12 Then
'''         GetPeriod_FromDate = "24"
'''         GoTo BEFORE_EXIT
'''      Else
'''         GetPeriod_FromDate = "12"
'''         GoTo BEFORE_EXIT
'''      End If
'''   End If
   
   '07/12/2004
   GetPeriod_FromDate = GetPeriod(pData)
   '07/12/2004
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPeriod_FromDate")
   Err.Raise gErrhandler.LastErrNo, "GetPeriod", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 2, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C20_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C20_MAKE_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C20_UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C20_UNIT_CODE", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 14
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mAgrd.Init(C_Column)
   Call mGrdData.InitObject(grdData, mAgrd, , False)


   mGrdData.AutoSortColumn = False
   mGrdData.NotColumnResize = True
   grdData.AllowEdit = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetDate(CboSel As ComboSelect, Index As Integer)
On Error GoTo ErrHandle

   If CboSel.Text = "" Then
      mskDate(Index).Text = gConstMskDate
   Else
      If mskDate(Index).Text <> gConstMskDate Then
         GoTo BEFORE_EXIT
      Else
         If Not Validate_Date(mskDate(MSKDATE_INDEX_AUDIT_NAME).Text, , , , False) Then GoTo BEFORE_EXIT
         mskDate(Index).Text = mskDate(MSKDATE_INDEX_AUDIT_NAME).Text
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMskDate")
   Err.Raise gErrhandler.LastErrNo, "SetMskDate", gErrhandler.LastErrMsg
End Sub

Private Sub cboAuditName_Click()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboAuditName_Change()
   txtAuditPosition.Text = cboAuditName.Text2
End Sub

Private Sub cboAccName_Click()
On Error GoTo ErrHandle

   txtAccPosition.Text = cboAccName.Text2
   
   Call SetDate(cboAccName, MSKDATE_INDEX_ACCNAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAccName_Change()
On Error GoTo ErrHandle

   txtAccPosition.Text = cboAccName.Text2
   
   Call SetDate(cboAccName, MSKDATE_INDEX_ACCNAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSenderName_Click()
On Error GoTo ErrHandle

   txtSenderPosition.Text = cboSenderName.Text2
   
   Call SetDate(cboSenderName, MSKDATE_INDEX_SENDER_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSenderName_Change()
On Error GoTo ErrHandle

   txtSenderPosition.Text = cboSenderName.Text2
   
   Call SetDate(cboSenderName, MSKDATE_INDEX_SENDER_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSenderName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Click()
On Error GoTo ErrHandle
   
   txtApprPosition.Text = cboApprName.Text2
   
   Call SetDate(cboApprName, MSKDATE_INDEX_APPR_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboApprName_Change()
On Error GoTo ErrHandle

   txtApprPosition.Text = cboApprName.Text2
   
   Call SetDate(cboApprName, MSKDATE_INDEX_APPR_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApprName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadOffName_Click()
On Error GoTo ErrHandle

   txtHeadOffPosition.Text = cboHeadOffName.Text2
   
   Call SetDate(cboHeadOffName, MSKDATE_INDEX_HEADOFF_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadOffName_Change()
On Error GoTo ErrHandle

   txtHeadOffPosition.Text = cboHeadOffName.Text2
   
   Call SetDate(cboHeadOffName, MSKDATE_INDEX_HEADOFF_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadOffName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStoreName_Click()
On Error GoTo ErrHandle

   txtStorePosition.Text = cboStoreName.Text2
   
   Call SetDate(cboStoreName, MSKDATE_INDEX_STORE_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStoreName_Change()
On Error GoTo ErrHandle

   txtStorePosition.Text = cboStoreName.Text2

   Call SetDate(cboStoreName, MSKDATE_INDEX_STORE_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadstoreName_Click()
On Error GoTo ErrHandle

   txtHeadStorePosition.Text = cboHeadStoreName.Text2
   
   Call SetDate(cboHeadStoreName, MSKDATE_INDEX_HEADSTORE_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadstoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboHeadstoreName_Change()
On Error GoTo ErrHandle

   txtHeadStorePosition.Text = cboHeadStoreName.Text2
   
   Call SetDate(cboHeadStoreName, MSKDATE_INDEX_HEADSTORE_NAME)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboHeadstoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateMaskedDate(obj As MaskEdBox, name As String, Optional isRequire As Boolean = True, Optional ByVal smartTabIndex As Integer) As Boolean
On Error GoTo ErrHandle
   
   ValidateMaskedDate = False
   
   If Not Validate_Date(obj.Text, isRequire, , name) Then
      Me.Enabled = True
      If smartTabIndex >= 0 Then SmartTab.Selected(smartTabIndex) = True
      If obj.Enabled And obj.Visible Then
         obj.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMaskedDate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMaskedDate")
   Err.Raise gErrhandler.LastErrNo, "ValidateMaskedDate", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle
   
   Select Case Status
      Case CONST_TRANS_FLAG_REC_OPEN
         DecodeDocStatus = CONST_TRANS_FLAG_REC_OPEN_DESC
      Case CONST_TRANS_FLAG_REC_NO
         DecodeDocStatus = CONST_TRANS_FLAG_REC_NO_DESC
      Case CONST_TRANS_FLAG_REC_YES
         DecodeDocStatus = CONST_TRANS_FLAG_REC_YES_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function ApproveTransPro() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   ApproveTransPro = False
   
   strServiceName = "E7_ApproveTransPro"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", DateDMY2YMD(mskTRANS_DATE.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskTRANS_DATE.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   ApproveTransPro = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveTransPro")
   Err.Raise gErrhandler.LastErrNo, "ApproveTransPro", gErrhandler.LastErrMsg
End Function

Private Function CancelTransPro() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   CancelTransPro = False
   
   strServiceName = "E7_CancelTransPro"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mData(CH_TRANS_ID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelTransPro = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelTransPro")
   Err.Raise gErrhandler.LastErrNo, "CancelTransPro", gErrhandler.LastErrMsg
End Function
