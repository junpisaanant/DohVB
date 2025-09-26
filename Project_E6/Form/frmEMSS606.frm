VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS606 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7455
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7455
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   38
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1560
      TabIndex        =   39
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   3000
      TabIndex        =   40
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4455
      TabIndex        =   41
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "การตรวจรับพัสดุ (พ.1-28/1)"
      Height          =   6675
      Left            =   45
      TabIndex        =   87
      Top             =   0
      Width           =   11655
      Begin EMS.SmartTextBox mskF128_DATE_P4 
         Height          =   315
         Left            =   10470
         TabIndex        =   169
         TabStop         =   0   'False
         Top             =   660
         Width           =   1035
         _ExtentX        =   1826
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   3150
         Style           =   1  'Graphical
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   1380
         Width           =   375
      End
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Left            =   3570
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   5880
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF1281_NO 
         Height          =   315
         Left            =   1350
         TabIndex        =   0
         Top             =   300
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtUPDATE_DATETIME 
         Height          =   315
         Left            =   9675
         TabIndex        =   88
         TabStop         =   0   'False
         Top             =   6255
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
      Begin EMS.SmartTextBox txtUPDATE_USER 
         Height          =   315
         Left            =   6390
         TabIndex        =   89
         TabStop         =   0   'False
         Top             =   6255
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
      Begin EMS.SmartTextBox txtCREATE_USER 
         Height          =   315
         Left            =   645
         TabIndex        =   90
         TabStop         =   0   'False
         Top             =   6255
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
      Begin EMS.SmartTextBox txtPROCURE_METHOD 
         Height          =   315
         Left            =   2490
         TabIndex        =   103
         TabStop         =   0   'False
         Top             =   660
         Width           =   3760
         _ExtentX        =   6641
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
      Begin EMS.SmartTextBox txtPART_TYPE 
         Height          =   315
         Left            =   1350
         TabIndex        =   4
         Top             =   1020
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
      Begin EMS.SmartTextBox txtFORM_TYPE 
         Height          =   315
         Left            =   5310
         TabIndex        =   104
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2115
         _ExtentX        =   3731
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
      Begin EMS.SmartTextBox txtCONSIGN_LOC 
         Height          =   315
         Left            =   5310
         TabIndex        =   105
         TabStop         =   0   'False
         Top             =   1380
         Width           =   6210
         _ExtentX        =   10954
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
      Begin EMS.SmartTextBox txtF128_NO 
         Height          =   315
         Left            =   7890
         TabIndex        =   119
         TabStop         =   0   'False
         Top             =   660
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskF1281_DATE_P3 
         Height          =   300
         Left            =   4800
         TabIndex        =   2
         Top             =   300
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtNO 
         Height          =   315
         Left            =   7890
         TabIndex        =   121
         TabStop         =   0   'False
         Top             =   1020
         Width           =   2175
         _ExtentX        =   3836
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
      Begin EMS.SmartTextBox txtREQ_TYPE 
         Height          =   315
         Left            =   1350
         TabIndex        =   124
         TabStop         =   0   'False
         Top             =   660
         Width           =   555
         _ExtentX        =   979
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
      Begin MSMask.MaskEdBox mskEXPIRE_DATE_P2 
         Height          =   300
         Left            =   2010
         TabIndex        =   5
         Top             =   1380
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF101_NO 
         Height          =   315
         Left            =   7890
         TabIndex        =   126
         TabStop         =   0   'False
         Top             =   300
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtCREATE_DATETIME 
         Height          =   315
         Left            =   3660
         TabIndex        =   129
         TabStop         =   0   'False
         Top             =   6255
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
      Begin EMS.SmartTextBox mskF101_DATE_P5 
         Height          =   315
         Left            =   10470
         TabIndex        =   170
         TabStop         =   0   'False
         Top             =   300
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox mskDATE_P6 
         Height          =   315
         Left            =   10470
         TabIndex        =   171
         TabStop         =   0   'False
         Top             =   1020
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   315
         Left            =   180
         TabIndex        =   6
         Top             =   1815
         Width           =   2385
         _ExtentX        =   4207
         _ExtentY        =   556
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
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFF0E1&
         Height          =   4005
         Left            =   135
         TabIndex        =   153
         Top             =   2145
         Width           =   11355
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   4
            Left            =   9360
            Style           =   1  'Graphical
            TabIndex        =   154
            TabStop         =   0   'False
            Top             =   1290
            Width           =   375
         End
         Begin EMS.SmartTextBox txtPlanCode 
            Height          =   315
            Left            =   5730
            TabIndex        =   26
            Top             =   930
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtMoneyCode 
            Height          =   315
            Left            =   5730
            TabIndex        =   28
            Top             =   1650
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtPlanName 
            Height          =   675
            Left            =   2100
            TabIndex        =   25
            Top             =   570
            Width           =   3540
            _ExtentX        =   6244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            MultiLine       =   -1  'True
            ScrollBars      =   2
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
         Begin EMS.SmartTextBox txtBUDGET_YEAR 
            Height          =   315
            Left            =   4965
            TabIndex        =   24
            Top             =   210
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin MSMask.MaskEdBox mskGfDate 
            Height          =   300
            Left            =   8220
            TabIndex        =   36
            Top             =   1290
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtFundCode 
            Height          =   315
            Left            =   5730
            TabIndex        =   27
            Top             =   1290
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtActCode 
            Height          =   315
            Left            =   5730
            TabIndex        =   30
            Top             =   2370
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   999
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
         Begin EMS.SmartTextBox txtBudgetCode 
            Height          =   315
            Left            =   5730
            TabIndex        =   32
            Top             =   2730
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtFundReserveNo 
            Height          =   315
            Left            =   5730
            TabIndex        =   33
            Top             =   3090
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtActName 
            Height          =   315
            Left            =   2100
            TabIndex        =   29
            Top             =   2370
            Width           =   3540
            _ExtentX        =   6244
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
         Begin EMS.SmartTextBox txtBudgetName 
            Height          =   315
            Left            =   2100
            TabIndex        =   31
            Top             =   2730
            Width           =   3540
            _ExtentX        =   6244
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
         Begin EMS.SmartTextBox txtTotAmount 
            Height          =   315
            Left            =   8220
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   570
            Width           =   1650
            _ExtentX        =   2910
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
         Begin EMS.SmartTextBox txtGfNo 
            Height          =   315
            Left            =   8220
            TabIndex        =   35
            Top             =   930
            Width           =   2940
            _ExtentX        =   5186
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
         Begin EMS.SmartTextBox txtPoNo 
            Height          =   315
            Left            =   8220
            TabIndex        =   37
            Top             =   1650
            Width           =   2940
            _ExtentX        =   5186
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
         Begin VB.Label Label64 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            Height          =   255
            Left            =   9780
            TabIndex        =   168
            Top             =   600
            Width           =   435
         End
         Begin VB.Label Label63 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ PO"
            Height          =   255
            Left            =   7380
            TabIndex        =   167
            Top             =   1650
            Width           =   795
         End
         Begin VB.Label Label62 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ GF"
            Height          =   255
            Left            =   7380
            TabIndex        =   166
            Top             =   960
            Width           =   795
         End
         Begin VB.Label Label61 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            Height          =   255
            Left            =   7380
            TabIndex        =   165
            Top             =   600
            Width           =   795
         End
         Begin VB.Label Label60 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่เอกสารสำรองเงิน"
            Height          =   315
            Left            =   300
            TabIndex        =   164
            Top             =   3090
            Width           =   1740
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสงบประมาณ"
            Height          =   315
            Left            =   300
            TabIndex        =   163
            Top             =   2730
            Width           =   1740
         End
         Begin VB.Label Label58 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสกิจกรรมหลัก"
            Height          =   315
            Left            =   300
            TabIndex        =   162
            Top             =   2370
            Width           =   1740
         End
         Begin VB.Label Label57 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสศูนย์ต้นทุน"
            Height          =   255
            Left            =   735
            TabIndex        =   161
            Top             =   1320
            Width           =   1305
         End
         Begin VB.Label Label56 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            Height          =   255
            Left            =   4005
            TabIndex        =   160
            Top             =   210
            Width           =   915
         End
         Begin VB.Label Label55 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   255
            Left            =   7680
            TabIndex        =   159
            Top             =   1290
            Width           =   495
         End
         Begin VB.Label Label54 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัส"
            Height          =   255
            Left            =   6285
            TabIndex        =   158
            Top             =   240
            Width           =   375
         End
         Begin VB.Label Label53 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการผูกพันงบประมาณ"
            Height          =   315
            Left            =   300
            TabIndex        =   157
            Top             =   2010
            Width           =   1740
         End
         Begin VB.Label Label52 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสแหล่งของเงิน"
            Height          =   255
            Left            =   765
            TabIndex        =   156
            Top             =   1680
            Width           =   1275
         End
         Begin VB.Label Label49 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "แผนงาน"
            Height          =   255
            Left            =   1365
            TabIndex        =   155
            Top             =   570
            Width           =   675
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFF0E1&
         Height          =   4005
         Left            =   135
         TabIndex        =   49
         Top             =   2145
         Width           =   11355
         Begin VB.Frame fraFine 
            BackColor       =   &H00FFF0E1&
            Caption         =   "ค่าปรับ"
            Height          =   1395
            Left            =   6300
            TabIndex        =   150
            Top             =   2310
            Width           =   4815
            Begin EMS.SmartTextBox txtFINE_AMOUNT 
               Height          =   315
               Left            =   900
               TabIndex        =   22
               TabStop         =   0   'False
               Top             =   300
               Width           =   1380
               _ExtentX        =   2434
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   3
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
            Begin EMS.SmartTextBox txtFINE_REMARK 
               Height          =   315
               Left            =   900
               TabIndex        =   23
               TabStop         =   0   'False
               Top             =   660
               Width           =   3705
               _ExtentX        =   6535
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label50 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าปรับ"
               Height          =   255
               Left            =   120
               TabIndex        =   152
               Top             =   330
               Width           =   735
            End
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               Height          =   255
               Left            =   120
               TabIndex        =   151
               Top             =   660
               Width           =   735
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFF0E1&
            Caption         =   "รายชื่อคณะกรรมการตรวจรับพัสดุ"
            Height          =   1815
            Left            =   195
            TabIndex        =   138
            Top             =   315
            Width           =   5955
            Begin EMS.SmartTextBox txtCOMMITTEE1_NAME 
               Height          =   315
               Left            =   240
               TabIndex        =   7
               TabStop         =   0   'False
               Top             =   570
               Width           =   1995
               _ExtentX        =   3519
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
            Begin EMS.SmartTextBox txtCOMMITTEE2_NAME 
               Height          =   315
               Left            =   240
               TabIndex        =   10
               TabStop         =   0   'False
               Top             =   945
               Width           =   1995
               _ExtentX        =   3519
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
            Begin EMS.SmartTextBox txtCOMMITTEE3_NAME 
               Height          =   315
               Left            =   240
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   1320
               Width           =   1995
               _ExtentX        =   3519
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
            Begin EMS.SmartTextBox txtCOMMITTEE1_POS 
               Height          =   315
               Left            =   2280
               TabIndex        =   8
               TabStop         =   0   'False
               Top             =   570
               Width           =   1875
               _ExtentX        =   3307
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
            Begin EMS.SmartTextBox txtCOMMITTEE2_POS 
               Height          =   315
               Left            =   2280
               TabIndex        =   11
               TabStop         =   0   'False
               Top             =   945
               Width           =   1875
               _ExtentX        =   3307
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
            Begin EMS.SmartTextBox txtCOMMITTEE3_POS 
               Height          =   315
               Left            =   2280
               TabIndex        =   14
               TabStop         =   0   'False
               Top             =   1320
               Width           =   1875
               _ExtentX        =   3307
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
            Begin EMS.SmartTextBox txtCOMMITTEE1_RES 
               Height          =   315
               Left            =   4200
               TabIndex        =   9
               TabStop         =   0   'False
               Top             =   570
               Width           =   1635
               _ExtentX        =   2884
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
            Begin EMS.SmartTextBox txtCOMMITTEE2_RES 
               Height          =   315
               Left            =   4200
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   945
               Width           =   1635
               _ExtentX        =   2884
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
            Begin EMS.SmartTextBox txtCOMMITTEE3_RES 
               Height          =   315
               Left            =   4200
               TabIndex        =   15
               TabStop         =   0   'False
               Top             =   1320
               Width           =   1635
               _ExtentX        =   2884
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
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อ"
               Height          =   255
               Left            =   1020
               TabIndex        =   144
               Top             =   270
               Width           =   315
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   255
               Left            =   2820
               TabIndex        =   143
               Top             =   270
               Width           =   735
            End
            Begin VB.Label Label11 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "1"
               Height          =   255
               Left            =   60
               TabIndex        =   142
               Top             =   570
               Width           =   315
            End
            Begin VB.Label Label12 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "2"
               Height          =   255
               Left            =   60
               TabIndex        =   141
               Top             =   945
               Width           =   315
            End
            Begin VB.Label Label13 
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "3"
               Height          =   255
               Left            =   60
               TabIndex        =   140
               Top             =   1320
               Width           =   315
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ความรับผิดชอบ"
               Height          =   255
               Left            =   4440
               TabIndex        =   139
               Top             =   270
               Width           =   1155
            End
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00FFF0E1&
            Caption         =   "สำหรับเจ้าหน้าที่ศูนย์เครื่องจักรกลผู้รับพัสดุ"
            Height          =   1380
            Left            =   195
            TabIndex        =   134
            Top             =   2325
            Width           =   5955
            Begin EMS.SmartTextBox txtCONSIGNEE_NAME 
               Height          =   315
               Left            =   240
               TabIndex        =   19
               TabStop         =   0   'False
               Top             =   555
               Width           =   2715
               _ExtentX        =   4789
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
            Begin EMS.SmartTextBox txtCONSIGNEE_POS 
               Height          =   315
               Left            =   3000
               TabIndex        =   20
               TabStop         =   0   'False
               Top             =   555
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
            Begin MSMask.MaskEdBox mskCONSIGNEE_DATE_P1 
               Height          =   300
               Left            =   3000
               TabIndex        =   21
               Top             =   915
               Width           =   1035
               _ExtentX        =   1826
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3960
               TabIndex        =   137
               Top             =   255
               Width           =   735
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1380
               TabIndex        =   136
               Top             =   255
               Width           =   315
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFF0E1&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ตรวจรับ"
               Height          =   255
               Left            =   2040
               TabIndex        =   135
               Top             =   915
               Width           =   915
            End
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   10875
            Style           =   1  'Graphical
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   900
            Width           =   375
         End
         Begin EMS.SmartTextBox txtREMARK 
            Height          =   315
            Left            =   6990
            TabIndex        =   18
            Top             =   1245
            Width           =   4260
            _ExtentX        =   7514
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
         Begin MSMask.MaskEdBox mskMOF_DOC_DATE 
            Height          =   300
            Left            =   9765
            TabIndex        =   17
            Top             =   900
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtMOF_DOC_NO 
            Height          =   315
            Left            =   6990
            TabIndex        =   16
            Top             =   900
            Width           =   2100
            _ExtentX        =   3704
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
         Begin VB.Label Label46 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ฎีกา"
            Height          =   255
            Left            =   9120
            TabIndex        =   149
            Top             =   960
            Width           =   630
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   255
            Left            =   6240
            TabIndex        =   146
            Top             =   1260
            Width           =   705
         End
         Begin VB.Label Label45 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ฎีกา"
            Height          =   255
            Left            =   6300
            TabIndex        =   145
            Top             =   960
            Width           =   645
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFF0E1&
         Height          =   4005
         Left            =   135
         TabIndex        =   47
         Top             =   2145
         Width           =   11355
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   10485
            Style           =   1  'Graphical
            TabIndex        =   118
            TabStop         =   0   'False
            Top             =   3570
            Width           =   375
         End
         Begin EMS.SmartTextBox txtCODE1 
            Height          =   315
            Left            =   4320
            TabIndex        =   53
            Top             =   690
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtCODE2 
            Height          =   315
            Left            =   4320
            TabIndex        =   55
            Top             =   1050
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtCODE3 
            Height          =   315
            Left            =   4320
            TabIndex        =   59
            Top             =   1770
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtCODE4 
            Height          =   315
            Left            =   4320
            TabIndex        =   61
            Top             =   2130
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtCODE5 
            Height          =   315
            Left            =   9360
            TabIndex        =   63
            Top             =   690
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtCODE6 
            Height          =   315
            Left            =   9360
            TabIndex        =   66
            Top             =   1050
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtDESC1 
            Height          =   315
            Left            =   930
            TabIndex        =   52
            Top             =   690
            Width           =   3330
            _ExtentX        =   5874
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtDESC2 
            Height          =   315
            Left            =   1155
            TabIndex        =   54
            Top             =   1050
            Width           =   3105
            _ExtentX        =   5477
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtDESC3 
            Height          =   315
            Left            =   930
            TabIndex        =   58
            Top             =   1770
            Width           =   3330
            _ExtentX        =   5874
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtDESC4 
            Height          =   315
            Left            =   1335
            TabIndex        =   60
            Top             =   2130
            Width           =   2925
            _ExtentX        =   5159
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   25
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
         Begin EMS.SmartTextBox txtDESC5 
            Height          =   315
            Left            =   7230
            TabIndex        =   62
            Top             =   690
            Width           =   2070
            _ExtentX        =   3651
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
         Begin EMS.SmartTextBox txtDESC6 
            Height          =   315
            Left            =   6780
            TabIndex        =   65
            Top             =   1050
            Width           =   2520
            _ExtentX        =   4445
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   25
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
         Begin EMS.SmartTextBox txtDESC7 
            Height          =   315
            Left            =   6795
            TabIndex        =   71
            Top             =   1770
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtAPPR_SEQ 
            Height          =   315
            Left            =   6795
            TabIndex        =   85
            Top             =   3570
            Width           =   1515
            _ExtentX        =   2672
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
         Begin EMS.SmartTextBox txtDESC8 
            Height          =   315
            Left            =   9360
            TabIndex        =   84
            Top             =   3210
            Width           =   1885
            _ExtentX        =   3334
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   99999999.99
            MaxLength       =   13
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
         Begin EMS.SmartTextBox txtBUDGET_YEAR_ 
            Height          =   315
            Left            =   2775
            TabIndex        =   51
            Top             =   330
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCODE7 
            Height          =   315
            Left            =   9360
            TabIndex        =   72
            Top             =   1770
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin MSMask.MaskEdBox mskAPPR_DATE_P2 
            Height          =   300
            Left            =   9360
            TabIndex        =   86
            Top             =   3570
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDESC9 
            Height          =   315
            Left            =   930
            TabIndex        =   56
            Top             =   1410
            Width           =   3330
            _ExtentX        =   5874
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCODE9 
            Height          =   315
            Left            =   4320
            TabIndex        =   57
            Top             =   1410
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtDESC10 
            Height          =   315
            Left            =   6795
            TabIndex        =   83
            Top             =   3210
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999
            MaxLength       =   7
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
         Begin EMS.SmartTextBox txtAMOUNT5 
            Height          =   315
            Left            =   10125
            TabIndex        =   64
            Top             =   690
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtAMOUNT6 
            Height          =   315
            Left            =   10125
            TabIndex        =   67
            Top             =   1050
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtAMOUNT7 
            Height          =   315
            Left            =   10125
            TabIndex        =   73
            Top             =   1770
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtCODE62 
            Height          =   315
            Left            =   9360
            TabIndex        =   69
            Top             =   1410
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtDESC62 
            Height          =   315
            Left            =   6780
            TabIndex        =   68
            Top             =   1410
            Width           =   2520
            _ExtentX        =   4445
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   25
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
         Begin EMS.SmartTextBox txtAMOUNT62 
            Height          =   315
            Left            =   10125
            TabIndex        =   70
            Top             =   1410
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtDESC72 
            Height          =   315
            Left            =   6795
            TabIndex        =   74
            Top             =   2130
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCODE72 
            Height          =   315
            Left            =   9360
            TabIndex        =   75
            Top             =   2130
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtAMOUNT72 
            Height          =   315
            Left            =   10125
            TabIndex        =   76
            Top             =   2130
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtDESC73 
            Height          =   315
            Left            =   6795
            TabIndex        =   77
            Top             =   2490
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCODE73 
            Height          =   315
            Left            =   9360
            TabIndex        =   78
            Top             =   2490
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtAMOUNT73 
            Height          =   315
            Left            =   10125
            TabIndex        =   79
            Top             =   2490
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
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
         Begin EMS.SmartTextBox txtDESC74 
            Height          =   315
            Left            =   6795
            TabIndex        =   80
            Top             =   2850
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   30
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
         Begin EMS.SmartTextBox txtCODE74 
            Height          =   315
            Left            =   9360
            TabIndex        =   81
            Top             =   2850
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtAMOUNT74 
            Height          =   315
            Left            =   10125
            TabIndex        =   82
            Top             =   2850
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999.99
            MaxLength       =   12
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
         Begin VB.Label Label48 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงิน"
            Height          =   255
            Left            =   10305
            TabIndex        =   148
            Top             =   435
            Width           =   825
         End
         Begin VB.Label Label47 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัส"
            Height          =   255
            Left            =   9570
            TabIndex        =   147
            Top             =   435
            Width           =   375
         End
         Begin VB.Label Label44 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนใบสำคัญ"
            Height          =   255
            Left            =   5535
            TabIndex        =   133
            Top             =   3225
            Width           =   1185
         End
         Begin VB.Label Label43 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ฉบับ"
            Height          =   255
            Left            =   8370
            TabIndex        =   132
            Top             =   3225
            Width           =   360
         End
         Begin VB.Label Label42 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "งบรายจ่าย"
            Height          =   255
            Left            =   120
            TabIndex        =   131
            Top             =   1410
            Width           =   825
         End
         Begin VB.Label Label41 
            BackColor       =   &H00FFF0E1&
            Caption         =   "บาท"
            Height          =   255
            Left            =   11355
            TabIndex        =   130
            Top             =   3210
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Label Label34 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            Height          =   255
            Left            =   1815
            TabIndex        =   117
            Top             =   330
            Width           =   915
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   255
            Left            =   8790
            TabIndex        =   116
            Top             =   3570
            Width           =   495
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "อนุมัติงวดที่"
            Height          =   255
            Left            =   5850
            TabIndex        =   115
            Top             =   3570
            Width           =   855
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รวมเงิน"
            Height          =   255
            Left            =   8760
            TabIndex        =   114
            Top             =   3225
            Width           =   555
         End
         Begin VB.Label Label30 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัส"
            Height          =   255
            Left            =   4515
            TabIndex        =   113
            Top             =   390
            Width           =   375
         End
         Begin VB.Label Label29 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสย่อยหมวดรายจ่าย"
            Height          =   255
            Left            =   5160
            TabIndex        =   112
            Top             =   1770
            Width           =   1590
         End
         Begin VB.Label Label24 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมวดรายจ่ายที่ขอเบิก"
            Height          =   255
            Left            =   5160
            TabIndex        =   111
            Top             =   1050
            Width           =   1575
         End
         Begin VB.Label Label23 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "หมวดรายจ่ายตามงบประมาณ"
            Height          =   255
            Left            =   5190
            TabIndex        =   110
            Top             =   690
            Width           =   2055
         End
         Begin VB.Label Label22 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล เจ้าของงบประมาณ"
            Height          =   435
            Left            =   60
            TabIndex        =   109
            Top             =   2100
            Width           =   1260
         End
         Begin VB.Label Label21 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "กิจกรรม"
            Height          =   255
            Left            =   120
            TabIndex        =   108
            Top             =   1770
            Width           =   915
         End
         Begin VB.Label Label20 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "งาน/โครงการ"
            Height          =   255
            Left            =   120
            TabIndex        =   107
            Top             =   1050
            Width           =   1005
         End
         Begin VB.Label Label18 
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "แผนงาน"
            Height          =   255
            Left            =   120
            TabIndex        =   106
            Top             =   690
            Width           =   675
         End
      End
      Begin VB.Label Label40 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบขอซื้อ/จ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6600
         TabIndex        =   128
         Top             =   360
         Width           =   1245
      End
      Begin VB.Label Label39 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10110
         TabIndex        =   127
         Top             =   360
         Width           =   315
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10110
         TabIndex        =   125
         Top             =   720
         Width           =   315
      End
      Begin VB.Label Label38 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "โดยวิธี"
         Height          =   195
         Left            =   1980
         TabIndex        =   123
         Top             =   720
         Width           =   465
      End
      Begin VB.Label Label37 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่"
         Height          =   195
         Left            =   7485
         TabIndex        =   122
         Top             =   1080
         Width           =   360
      End
      Begin VB.Label Label35 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสั่งซื้อ/สั่งจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6450
         TabIndex        =   120
         Top             =   720
         Width           =   1395
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตรวจรับแล้วส่งพัสดุไปที่"
         Height          =   255
         Left            =   3570
         TabIndex        =   102
         Top             =   1440
         Width           =   1695
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันสิ้นสุดการส่งมอบ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   570
         TabIndex        =   101
         Top             =   1433
         Width           =   1350
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10110
         TabIndex        =   100
         Top             =   1080
         Width           =   315
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทใบเบิก"
         Height          =   195
         Left            =   4230
         TabIndex        =   99
         Top             =   1080
         Width           =   1035
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทสิ่งของ"
         Height          =   255
         Left            =   330
         TabIndex        =   98
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดซื้อ / จัดจ้าง"
         Height          =   195
         Left            =   315
         TabIndex        =   97
         Top             =   720
         Width           =   990
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4275
         TabIndex        =   96
         Top             =   353
         Width           =   480
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   94
         Top             =   6255
         Width           =   855
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8730
         TabIndex        =   93
         Top             =   6255
         Width           =   1095
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2940
         TabIndex        =   92
         Top             =   6255
         Width           =   1095
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   165
         TabIndex        =   91
         Top             =   6255
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบตรวจรับเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   30
         TabIndex        =   95
         Top             =   330
         Width           =   1275
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   46
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8760
      TabIndex        =   44
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5880
      TabIndex        =   42
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   45
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearchF128 
      Caption         =   "ค้นหา พ.1-28"
      Height          =   375
      Left            =   7335
      TabIndex        =   43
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
Attribute VB_Name = "frmEMSS606"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS606"
Private Const FORM_TITLE = "การตรวจรับพัสดุ (พ.1-28/1)"
Private Const SCREEN_ID = "EMSS606"
Private mSCREEN_NO As String

Private Const MAX_ACT_CODE As Integer = 36

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode
Dim mavarData() As Variant
Dim mRowCount As Long

Private lost_focus_f1281_no As String

'ข้อมูล showdata all
Private msDoc_id As String
Private msDoc_date As String
Private msMoney_type As String

Private Type TypeInput_Stack
   F128_ID As String
   Org_ID As String
   Org_Code As String
   Org_Name As String
   BUDGET_TYPE As String
   F101_ID As String
   F101_NO As String
   F101_DATE As String
   Req_Type As String
   PROCURE_TYPE As String
   PROCURE_METHOD As String
   PROCURE_METHOD_DESC As String
   
   COMMITTEE1_NAME As String
   COMMITTEE1_POS As String
   COMMITTEE1_RES As String
   COMMITTEE2_NAME As String
   COMMITTEE2_POS As String
   COMMITTEE2_RES As String
   COMMITTEE3_NAME As String
   COMMITTEE3_POS As String
   COMMITTEE3_RES As String
   
   f128_no As String
   f128_date As String
   CONSIGN_LOC As String
   F020_id As String
   F020_NO As String
   F020_DATE As String
   PART_TYPE As String
   PART_REQ_ID As String
   
   DOC_DATE As String
   
   SERVICE_PRIVATE_ID As String
   DOC_NO As String
   START_DATE As String
   F1281_NO As String
   F1281_DATE_P3 As String
   EXPIRE_DATE_P2 As String
   CONSIGNEE_NAME As String
   CONSIGNEE_POS As String
   CONSIGNEE_DATE As String
   BUDGET_YEAR As String
   
   DESC1 As String
   CODE1 As String
   DESC2 As String
   CODE2 As String
   DESC3 As String
   CODE3 As String
   DESC4 As String
   CODE4 As String
   DESC5 As String
   CODE5 As String
   
   DESC6 As String
   CODE6 As String
   DESC7 As String
   CODE7 As String
   DESC8 As String
   DESC9 As String
   CODE9 As String
   DESC10 As String
   APPR_SEQ As String
   APPR_DATE As String
   DOC_STATUS As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   
   UPDATE_DATETIME As String
   
   SUPPLIER_ID As String
   SUPPLIER_CODE As String
   supplier_name As String
   VAT_TYPE As String
   VAT_RATE As String
   CONSIGNEE_REMARK As String
   
   MOF_DOC_NO As String
   MOF_DOC_DATE As String
   
   AMOUNT5 As String
   AMOUNT6 As String
   AMOUNT62 As String
   AMOUNT7 As String
   AMOUNT72 As String
   AMOUNT73 As String
   AMOUNT74 As String
   
   CODE62 As String
   CODE72 As String
   CODE73 As String
   CODE74 As String
   
   DESC62 As String
   DESC72 As String
   DESC73 As String
   DESC74 As String
   
   FINE_FLAG As String
   FINE_AMOUNT As String
   FINE_REMARK As String
   
   NEW_FLAG As String
   PLAN_CODE As String
   PLAN_NAME As String
   FUND_CODE As String
   MONEY_CODE As String
   RELATE_BUDGET_CODE As String
   ACT_CODE As String
   ACT_NAME As String
   BUDGET_CODE As String
   BUDGET_NAME As String
   FUND_RESERVE_NO As String
   amount As String
   GF_NO As String
   GF_DATE As String
   PO_NO As String
   FINE_STATUS As String
   DEBIT_STATUS As String
   
   REF_DOC_TYPE As String
End Type

Private Enum GDCOL
   C_PLAN_CODE = 0
   C_PROJECT_CODE
   C_FUND_CODE
   C_MONEY_CODE
   
   C_EXP_GROUP_NAME
   C_ACC_CODE
   C_ACC_NAME
   
   C_RESERVE_AMT
   C_COUNT
End Enum

Private mImplementFlag As String

Private mF1281_606 As TypeInput_Stack
Private OldmF1281_606 As TypeInput_Stack
Private OldtxtBUDGET_YEAR_ As String
Private OldtxtF128_ID As String
Private OldtxtORG_ID As String
Private OldtxtORG_CODE As String
Private OldtxtORG_NAME As String
Private OldtxtBUDGET_TYPE As String
Private OldtxtF101_ID As String
Private OldtxtF101_NO As String
Private OldmskF101_DATE_P5 As String
Private OldtxtREQ_TYPE As String
Private OldtxtPROCURE_TYPE As String

Private OldtxtPROCURE_METHOD As String
Private OldtxtCOMMITTEE1_NAME As String
Private OldtxtCOMMITTEE1_POS As String
Private OldtxtCOMMITTEE1_RES As String
Private OldtxtCOMMITTEE2_NAME As String
Private OldtxtCOMMITTEE2_POS As String
Private OldtxtCOMMITTEE2_RES As String
Private OldtxtCOMMITTEE3_NAME As String
Private OldtxtCOMMITTEE3_POS As String
Private OldtxtCOMMITTEE3_RES As String

Private OldtxtF128_NO As String
Private OldmskF128_DATE_P4 As String
Private OldtxtCONSIGN_LOC As String
Private OldtxtF020_ID As String
Private OldtxtF020_NO As String
Private OldmskF020_DATE As String
Private OldtxtPART_TYPE As String
Private OldtxtPART_REQ_ID
Private OldtxtDOC_NO As String
Private OldmskDATE_P6 As String

Private OldtxtSERVICE_PRIVATE_ID As String
Private OldmskSTART_DATE As String
Private OldtxtF1281_NO As String
Private OldmskF1281_DATE_P3 As String
Private OldmskEXPIRE_DATE_P2 As String
Private OldtxtCONSIGNEE_NAME As String
Private OldtxtCONSIGNEE_POS As String
Private OldmskCONSIGNEE_DATE_P1 As String
Private OldtxtBUDGET_YEAR As String

Private Oldtxtdesc1 As String
Private OldtxtCODE1 As String
Private OldtxtDESC2 As String
Private OldtxtCODE2 As String
Private OldtxtDESC3 As String
Private OldtxtCODE3 As String
Private OldtxtDESC4 As String
Private OldtxtCODE4 As String
Private OldtxtDESC5 As String
Private OldtxtCODE5 As String

Private OldtxtDESC6 As String
Private OldtxtCODE6 As String
Private OldtxtDESC7 As String
Private OldtxtCODE7 As String
Private OldtxtDESC8 As String
Private OldtxtDESC9 As String
Private OldtxtCODE9 As String
Private OldtxtDESC10 As String
Private OldtxtAPPR_SEQ As String
Private OldmskAPPR_DATE_P2 As String
Private OldtxtDOC_STATUS As String
Private OldtxtCREATE_USER As String
Private OldtxtCREATE_DATETIME As String
Private OldtxtUPDATE_USER As String
Private OldtxtUPDATE_DATETIME As String

Private OldtxtDESC62 As String
Private OldtxtDESC72 As String
Private OldtxtDESC73 As String
Private OldtxtDESC74 As String

Private OldtxtCODE62 As String
Private OldtxtCODE72 As String
Private OldtxtCODE73 As String
Private OldtxtCODE74 As String

Private OldtxtAMOUNT5 As String
Private OldtxtAMOUNT6 As String
Private OldtxtAMOUNT62 As String
Private OldtxtAMOUNT7 As String
Private OldtxtAMOUNT72 As String
Private OldtxtAMOUNT73 As String
Private OldtxtAMOUNT74 As String

Private OldtxtMOF_DOC_NO As String
Private OldmskMOF_DOC_DATE As String
Private mOld_Doc_no As String

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Select Case Index
   
      Case 0
         Call ClickCalendar(mskF1281_DATE_P3)
         
      Case 1
         Call ClickCalendar(mskEXPIRE_DATE_P2)
      
      Case 2
         Call ClickCalendar(mskAPPR_DATE_P2)
      
      Case 3
         Call ClickCalendar(mskMOF_DOC_DATE)
      
      Case 4
         Call ClickCalendar(mskGfDate)
         
   End Select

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

Private Sub cmdExit_Click()
   
   Me.Hide
   Unload Me

End Sub

Public Function Login() As Boolean
    
   Login = True
   
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim mclsArray As ClsReport
Dim errcode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF604
   
   Set mclsArray.VSPrinter = frmPreview.mSVSP


   Call mclsArray.AddParam(txtF1281_NO.Text, "F1281_NO")
   Call mclsArray.AddParam(gCurrBudgetEquipType, "BUDGET_TYPE")
   Call mclsArray.AddParam(gUser.Org_ID, "ORG_ID")
   
'############# Preview Report ################
   If Not mclsArray.Previews(errcode) Then GoTo BEFORE_EXIT
   
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)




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
   If Not mLock.lockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      frmEMSS625.Show vbModal, Me
      If frmEMSS625.Choose Then
         lost_focus_f1281_no = ""
         Call ClearAll
         Call Clear_mF1281_606
         mF1281_606.F128_ID = frmEMSS625.gF128_ID
         mF1281_606.F1281_NO = frmEMSS625.gF1281_NO
         mF1281_606.f128_date = frmEMSS625.gF1281_DATE
         Call LoadData
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      Else
         iMode = iModeOld
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         
      End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS625)
   Set frmEMSS625 = Nothing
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

Private Sub cmdSearchF128_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      frmEMSS624.lSTATUS = "N"
      frmEMSS624.Show vbModal, Me
      If frmEMSS624.Choose Then
         
         mF1281_606.F128_ID = frmEMSS624.gF128_ID
         mF1281_606.f128_no = frmEMSS624.gF128_NO
         mF1281_606.f128_date = frmEMSS624.gF128_DATE
         mF1281_606.SUPPLIER_ID = frmEMSS624.gSUPPLIER_ID
         mF1281_606.SUPPLIER_CODE = frmEMSS624.gSUPPLIER_CODE
         mF1281_606.supplier_name = frmEMSS624.gSUPPLIER_NAME
         mF1281_606.Req_Type = frmEMSS624.gREQ_TYPE
         gCurrReq_Type = mF1281_606.Req_Type
         mF1281_606.PROCURE_METHOD = frmEMSS624.gPROCURE_METHOD
         mF1281_606.DOC_STATUS = frmEMSS624.gDOC_STATUS
         mF1281_606.VAT_TYPE = frmEMSS624.gVAT_TYPE
         mF1281_606.VAT_RATE = frmEMSS624.gVAT_RATE
         mF1281_606.amount = frmEMSS624.gF128_AMOUNT
         Call LoadData_128
         Call LoadData_Committee
         
         txtTotAmount.Text = mF1281_606.amount

         
      Else
         iMode = iModeOld
         
      End If
      
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS624)
   Set frmEMSS624 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchF128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   
End Sub

Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      frmEMSS625.Show vbModal, Me
      If frmEMSS625.Choose Then
         lost_focus_f1281_no = ""
         Call ClearAll
         Call Clear_mF1281_606
         mF1281_606.F128_ID = frmEMSS625.gF128_ID
         mF1281_606.F1281_NO = frmEMSS625.gF1281_NO
         mF1281_606.f128_date = frmEMSS625.gF1281_DATE
         Call LoadData
         iMode = Ready
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
         
      Else
         iMode = iModeOld
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
      End If
   
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   Call Unload(frmEMSS625)
   Set frmEMSS625 = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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

   If Not mLock.lockUI Then
      Exit Sub
   End If
      
''   Call LoadData

''   lost_focus_f1281_no = ""
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdView.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSearchF128.tag = "ADD"
   
   iMode = Initial
   Call InitForm_Style(Me, True, True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   lost_focus_f1281_no = ""
     
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(4).Picture = LoadResPicture("CALENDAR", 0)
   Call InitTab
   mOld_Doc_no = ""
   
   Call ForeverLocked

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
Private Function InitTab()
On Error GoTo ErrHandle

   SmartTab1.AddMenu ("สำหรับเจ้าหน้าที่ศูนย์เครื่องจักรกลผู้รับพัสดุ")
   SmartTab1.AddMenu ("สำหรับเจ้าหน้าที่ศูนย์เครื่องจักรกลผู้ทำสัญญา/ใบสั่ง")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True

   Frame6.BackColor = COLOR_TAB_PANEL
   Frame5.BackColor = COLOR_TAB_PANEL
   fraFine.BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame4.BackColor = COLOR_TAB_PANEL
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitTab")
   Err.Raise gErrhandler.LastErrNo, "InitTab", gErrhandler.LastErrMsg
End Function
Public Sub ShowData_1281()
   
'   msDoc_id = frmEMSS625.sDoc_no
'   msDoc_date = frmEMSS625.sDoc_date
'
'   If msDoc_id = "" Then
'      Exit Sub
'   End If
'
'   'ข้อมูลลง text
'   txtDoc_no.Text = msDoc_id
'   mskDATE_P6(0).Text = msDoc_date
'
'   'ข้อมูลลง text
'   txtMethod.Text = "จัดซื้อ"
'   txtByMethod.Text = "สอบราคา"
'   txtGroup.Text = "วัสดุเครื่องจักร"
'   txtFormType.Text = "ใบเบิกภายในศูนย์เครื่องจักรกล"
'   txtFormNo.Text = "ศข.2/2546"
'   txtDate(0).Text = "05/06/2546"
'   txtDate(2).Text = "20/05/2546"
'   mskDATE_P6(1).Text = "05/06/2546"
'   txtRef_101.Text = "9105/46"
'   txtDate(1).Text = "01/06/2546"
'   txtRef_1281.Text = "240/250/30/46/147"
'   txtConsign_location.Text = "สำนักเครื่องกลและสื่อสาร เขตราชเทวี กทม."
'
'   txtCommittee1_name.Text = "นายวรินทร์ อุตกฤษฎ์"
'   txtCommittee1_pos.Text = "วิศวกรเครื่องกล 6"
'   txtCommittee1_res.Text = "ประธานกรรมการ"
'   txtCommittee2_name.Text = "นายสมพงษ์ ทูนทับ"
'   txtCommittee2_pos.Text = "นายช่างเครื่องกล 6"
'   txtCommittee2_res.Text = "กรรมการ"
'   txtCommittee3_name.Text = "นายเฉลา ผลฟักแฟง"
'   txtCommittee3_pos.Text = "เจ้าหน้าที่พัสดุ 5"
'   txtCommittee3_res.Text = "กรรมการ"
'
'   txtConsign_name.Text = "นายพีระ เกสรประทุม"
'   txtConsign_pos.Text = "เจ้าหน้าพัสดุ 5"
'   txtConsign_date.Text = "01/10/2546"
'
'   txt1.Text = "2546"
'   txt2.Text = ""
'   txt3.Text = ""
'   txt4.Text = "เงินทุนฯ"
'   txt5.Text = "961"
'   txt6.Text = ""
'   txt7.Text = ""
'   txt8.Text = "เงินทุนฯ"
'   txt9.Text = "961"
'   txt10.Text = ""
'   txt11.Text = ""
'   txt12.Text = "ค่าวัสดุอุปกรณ์"
'   txt13.Text = ""
'   txt14.Text = ""
'   txt15.Text = "337"
'   txt16.Text = "1,024,080.00"
'   txt17.Text = ""
   
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iModeOld = iMode
   iMode = Add
   Call ClearAll
   Call Clear_mF1281_606
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   If txtF1281_NO.Enabled Then
      txtF1281_NO.SetFocus
   End If
   
   Call SmartTab1.Click_Tab(0)
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = edit Then
      'Call ClearAll
      Call GetOld
      Call GetOld_mF1281_606
      Call LoadData
      iMode = iModeOld
      iModeOld = edit
   ElseIf iMode = Add Then
      Call ClearAll
      mLock.UnlockUI
      txtF1281_NO.SetFocus
      iMode = Initial
      iModeOld = Add
   End If
    
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If iModeOld = Add Then cmdView.Enabled = cBoolTag(cmdSearch.tag)
   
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
Dim iRow As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If

  

   iModeOld = iMode
   iMode = edit
   
   Call SaveOld
   Call SaveOld_mF1281_606
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   cmdEdit.Enabled = False
   
   If txtF1281_NO.Enabled Then
      txtF1281_NO.SetFocus
   End If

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   If MySaveClick Then
      'Call LoadData
      Me.Enabled = True
      lost_focus_f1281_no = Trim$(txtF1281_NO.Text)
      iMode = Ready
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
   End If
   
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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


Private Sub ClearField()
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is textbox) Or (TypeOf obj Is ComboBox) Then
           obj.Text = ""
       End If
   Next
   
   Exit Sub

End Sub


Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sRow As String

   If Not mLock.lockUI Then
      Exit Sub
   End If

   
   If MyDeleteClick Then
      Call ClearAll
      
      iMode = Initial
      Call SetButton(iMode)
      Call SetMode(Me, iMode)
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
Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MyDeleteClick = False
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   MyDeleteClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sF128_ID As String
Dim sOrg_ID As String
Dim sBudget_Type As String
Dim sUSER_NAME As String
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
   DeleteData = False

   sF128_ID = mF1281_606.F128_ID
   If Trim$(sF128_ID) = "" Then
      Call MsgBox(GetMsg(Missing_Data, "รหัสอ้างอิงเลขที่เอกสาร พ.1-28/1"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
      
   sOrg_ID = gUser.Org_ID
   sBudget_Type = gCurrBudgetEquipType
   sUSER_NAME = gUser.UserName

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_ID", sF128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", sUSER_NAME) Then GoTo BEFORE_EXIT
   'CALL SERVICE E6_DelF128_1
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_DelF128_1", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E6_DelF128_1" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_DelF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub ClearAll()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) Then
           obj.listindex = 0
       End If
       If (TypeOf obj Is MaskEdBox) Then
           obj.Text = gConstMskDate
       End If
   Next obj
   
   mImplementFlag = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearAll_Except(TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> TEMP_TEXT Then
           obj.Text = ""
       End If
       If (TypeOf obj Is ComboBox) Then
           obj.listindex = 0
       End If
       If (TypeOf obj Is MaskEdBox) Then
           obj.Text = gConstMskDate
       End If
   Next obj
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll_Except")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub Clear_mF1281_606()
On Error GoTo ErrHandle
   
   mF1281_606.F128_ID = ""
   mF1281_606.Org_ID = ""
   mF1281_606.Org_Code = ""
   mF1281_606.Org_Name = ""
   mF1281_606.BUDGET_TYPE = ""
   mF1281_606.F101_ID = ""
   mF1281_606.F101_NO = ""
   mF1281_606.F101_DATE = gConstMskDate
   mF1281_606.Req_Type = ""
   mF1281_606.PROCURE_TYPE = ""
   mF1281_606.PROCURE_METHOD = ""
   mF1281_606.COMMITTEE1_NAME = ""
   mF1281_606.COMMITTEE1_POS = ""
   mF1281_606.COMMITTEE1_RES = ""
   mF1281_606.COMMITTEE2_NAME = ""
   mF1281_606.COMMITTEE2_POS = ""
   mF1281_606.COMMITTEE2_RES = ""
   mF1281_606.COMMITTEE3_NAME = ""
   mF1281_606.COMMITTEE3_POS = ""
   mF1281_606.COMMITTEE3_RES = ""
   mF1281_606.f128_no = ""
   mF1281_606.f128_date = gConstMskDate
   mF1281_606.CONSIGN_LOC = ""
   mF1281_606.F020_id = ""
   mF1281_606.F020_NO = ""
   mF1281_606.F020_DATE = gConstMskDate
   mF1281_606.PART_TYPE = ""
   mF1281_606.PART_REQ_ID = ""
   mF1281_606.DOC_NO = ""
   mF1281_606.DOC_DATE = gConstMskDate
   mF1281_606.SERVICE_PRIVATE_ID = ""
   mF1281_606.DOC_NO = ""
   mF1281_606.START_DATE = gConstMskDate
   mF1281_606.F1281_NO = ""
   mF1281_606.F1281_DATE_P3 = gConstMskDate
   mF1281_606.EXPIRE_DATE_P2 = gConstMskDate
   mF1281_606.CONSIGNEE_NAME = ""
   mF1281_606.CONSIGNEE_POS = ""
   mF1281_606.CONSIGNEE_DATE = gConstMskDate
   mF1281_606.BUDGET_YEAR = ""
   mF1281_606.DESC1 = ""
   mF1281_606.CODE1 = ""
   mF1281_606.DESC2 = ""
   mF1281_606.CODE2 = ""
   mF1281_606.DESC3 = ""
   mF1281_606.CODE3 = ""
   mF1281_606.DESC4 = ""
   mF1281_606.CODE4 = ""
   mF1281_606.DESC5 = ""
   mF1281_606.CODE5 = ""
   mF1281_606.DESC6 = ""
   mF1281_606.CODE6 = ""
   mF1281_606.DESC7 = ""
   mF1281_606.CODE7 = ""
   mF1281_606.DESC8 = ""
   mF1281_606.DESC9 = ""
   mF1281_606.CODE9 = ""
   mF1281_606.DESC10 = ""
   mF1281_606.APPR_SEQ = ""
   mF1281_606.APPR_DATE = gConstMskDate
   mF1281_606.DOC_STATUS = ""
   mF1281_606.CREATE_USER = ""
   mF1281_606.CREATE_DATETIME = ""
   mF1281_606.UPDATE_USER = ""
   mF1281_606.UPDATE_DATETIME = ""
   
   mF1281_606.MOF_DOC_NO = ""
   mF1281_606.MOF_DOC_DATE = gConstMskDate
   
   mF1281_606.AMOUNT5 = ""
   mF1281_606.AMOUNT6 = ""
   mF1281_606.AMOUNT62 = ""
   mF1281_606.AMOUNT7 = ""
   mF1281_606.AMOUNT72 = ""
   mF1281_606.AMOUNT73 = ""
   mF1281_606.AMOUNT74 = ""
   
   mF1281_606.DESC62 = ""
   mF1281_606.DESC72 = ""
   mF1281_606.DESC73 = ""
   mF1281_606.DESC74 = ""
    
   mF1281_606.CODE62 = ""
   mF1281_606.CODE72 = ""
   mF1281_606.CODE73 = ""
   mF1281_606.CODE74 = ""
   mF1281_606.NEW_FLAG = ""

   mF1281_606.REF_DOC_TYPE = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_mF1281_606")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld_mF1281_606()
On Error GoTo ErrHandle

   OldmF1281_606.F128_ID = mF1281_606.F128_ID
   OldmF1281_606.Org_ID = mF1281_606.Org_ID
   OldmF1281_606.Org_Code = mF1281_606.Org_Code
   OldmF1281_606.Org_Name = mF1281_606.Org_Name
   OldmF1281_606.BUDGET_TYPE = mF1281_606.BUDGET_TYPE
   OldmF1281_606.F101_ID = mF1281_606.F101_ID
   OldmF1281_606.F101_NO = mF1281_606.F101_NO
   OldmF1281_606.F101_DATE = mF1281_606.F101_DATE
   OldmF1281_606.Req_Type = mF1281_606.Req_Type
   OldmF1281_606.PROCURE_TYPE = mF1281_606.PROCURE_TYPE
   
   OldmF1281_606.PROCURE_METHOD = mF1281_606.PROCURE_METHOD
   OldmF1281_606.COMMITTEE1_NAME = mF1281_606.COMMITTEE1_NAME
   OldmF1281_606.COMMITTEE1_POS = mF1281_606.COMMITTEE1_POS
   OldmF1281_606.COMMITTEE1_RES = mF1281_606.COMMITTEE1_RES
   OldmF1281_606.COMMITTEE2_NAME = mF1281_606.COMMITTEE2_NAME
   OldmF1281_606.COMMITTEE2_POS = mF1281_606.COMMITTEE2_POS
   OldmF1281_606.COMMITTEE2_RES = mF1281_606.COMMITTEE2_RES
   OldmF1281_606.COMMITTEE3_NAME = mF1281_606.COMMITTEE3_NAME
   OldmF1281_606.COMMITTEE3_POS = mF1281_606.COMMITTEE3_POS
   OldmF1281_606.COMMITTEE3_RES = mF1281_606.COMMITTEE3_RES
   
   OldmF1281_606.f128_no = mF1281_606.f128_no
   OldmF1281_606.f128_date = mF1281_606.f128_date
   OldmF1281_606.CONSIGN_LOC = mF1281_606.CONSIGN_LOC
   OldmF1281_606.F020_id = mF1281_606.F020_id
   OldmF1281_606.F020_NO = mF1281_606.F020_NO
   OldmF1281_606.F020_DATE = mF1281_606.F020_DATE
   OldmF1281_606.PART_TYPE = mF1281_606.PART_TYPE
   OldmF1281_606.PART_REQ_ID = mF1281_606.PART_REQ_ID
   OldmF1281_606.DOC_NO = mF1281_606.DOC_NO
   OldmF1281_606.DOC_DATE = mF1281_606.DOC_DATE
   
   OldmF1281_606.SERVICE_PRIVATE_ID = mF1281_606.SERVICE_PRIVATE_ID
   OldmF1281_606.DOC_NO = mF1281_606.DOC_NO
   OldmF1281_606.START_DATE = mF1281_606.START_DATE
   OldmF1281_606.F1281_NO = mF1281_606.F1281_NO
   OldmF1281_606.F1281_DATE_P3 = mF1281_606.F1281_DATE_P3
   OldmF1281_606.EXPIRE_DATE_P2 = mF1281_606.EXPIRE_DATE_P2
   OldmF1281_606.CONSIGNEE_NAME = mF1281_606.CONSIGNEE_NAME
   OldmF1281_606.CONSIGNEE_POS = mF1281_606.CONSIGNEE_POS
   OldmF1281_606.CONSIGNEE_DATE = mF1281_606.CONSIGNEE_DATE
   OldmF1281_606.BUDGET_YEAR = mF1281_606.BUDGET_YEAR
   
   OldmF1281_606.DESC1 = mF1281_606.DESC1
   OldmF1281_606.CODE1 = mF1281_606.CODE1
   OldmF1281_606.DESC2 = mF1281_606.DESC2
   OldmF1281_606.CODE2 = mF1281_606.CODE2
   OldmF1281_606.DESC3 = mF1281_606.DESC3
   OldmF1281_606.CODE3 = mF1281_606.CODE3
   OldmF1281_606.DESC4 = mF1281_606.DESC4
   OldmF1281_606.CODE4 = mF1281_606.CODE4
   OldmF1281_606.DESC5 = mF1281_606.DESC5
   OldmF1281_606.CODE5 = mF1281_606.CODE5
   
   OldmF1281_606.DESC6 = mF1281_606.DESC6
   OldmF1281_606.CODE6 = mF1281_606.CODE6
   OldmF1281_606.DESC7 = mF1281_606.DESC7
   OldmF1281_606.CODE7 = mF1281_606.CODE7
   OldmF1281_606.DESC8 = mF1281_606.DESC8
   OldmF1281_606.DESC9 = mF1281_606.DESC9
   OldmF1281_606.CODE9 = mF1281_606.CODE9
   OldmF1281_606.DESC10 = mF1281_606.DESC10
   OldmF1281_606.APPR_SEQ = mF1281_606.APPR_SEQ
   OldmF1281_606.APPR_DATE = mF1281_606.APPR_DATE
   OldmF1281_606.CREATE_USER = mF1281_606.CREATE_USER
   OldmF1281_606.CREATE_DATETIME = mF1281_606.CREATE_DATETIME
   OldmF1281_606.UPDATE_USER = mF1281_606.UPDATE_USER
   
   OldmF1281_606.UPDATE_DATETIME = mF1281_606.UPDATE_DATETIME
   
   OldmF1281_606.SUPPLIER_ID = mF1281_606.SUPPLIER_ID
   OldmF1281_606.SUPPLIER_CODE = mF1281_606.SUPPLIER_CODE
   OldmF1281_606.supplier_name = mF1281_606.supplier_name
   OldmF1281_606.DOC_STATUS = mF1281_606.DOC_STATUS
   OldmF1281_606.VAT_TYPE = mF1281_606.VAT_TYPE
   OldmF1281_606.VAT_RATE = mF1281_606.VAT_RATE
   
   OldmF1281_606.MOF_DOC_NO = mF1281_606.MOF_DOC_NO
   OldmF1281_606.MOF_DOC_DATE = mF1281_606.MOF_DOC_DATE
   
   OldmF1281_606.AMOUNT5 = mF1281_606.AMOUNT5
   OldmF1281_606.AMOUNT6 = mF1281_606.AMOUNT6
   OldmF1281_606.AMOUNT62 = mF1281_606.AMOUNT62
   OldmF1281_606.AMOUNT7 = mF1281_606.AMOUNT7
   OldmF1281_606.AMOUNT72 = mF1281_606.AMOUNT72
   OldmF1281_606.AMOUNT73 = mF1281_606.AMOUNT73
   OldmF1281_606.AMOUNT74 = mF1281_606.AMOUNT74
   
   OldmF1281_606.DESC62 = mF1281_606.DESC62
   OldmF1281_606.DESC72 = mF1281_606.DESC72
   OldmF1281_606.DESC73 = mF1281_606.DESC73
   OldmF1281_606.DESC74 = mF1281_606.DESC74
    
   OldmF1281_606.CODE62 = mF1281_606.CODE62
   OldmF1281_606.CODE72 = mF1281_606.CODE72
   OldmF1281_606.CODE73 = mF1281_606.CODE73
   OldmF1281_606.CODE74 = mF1281_606.CODE74
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld_mF1281_606")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld_mF1281_606()
On Error GoTo ErrHandle

   mF1281_606.F128_ID = OldmF1281_606.F128_ID
   mF1281_606.Org_ID = OldmF1281_606.Org_ID
   mF1281_606.Org_Code = OldmF1281_606.Org_Code
   mF1281_606.Org_Name = OldmF1281_606.Org_Name
   mF1281_606.BUDGET_TYPE = OldmF1281_606.BUDGET_TYPE
   mF1281_606.F101_ID = OldmF1281_606.F101_ID
   mF1281_606.F101_NO = OldmF1281_606.F101_NO
   mF1281_606.F101_DATE = OldmF1281_606.F101_DATE
   mF1281_606.Req_Type = OldmF1281_606.Req_Type
   mF1281_606.PROCURE_TYPE = OldmF1281_606.PROCURE_TYPE
   
   mF1281_606.PROCURE_METHOD = OldmF1281_606.PROCURE_METHOD
   mF1281_606.COMMITTEE1_NAME = OldmF1281_606.COMMITTEE1_NAME
   mF1281_606.COMMITTEE1_POS = OldmF1281_606.COMMITTEE1_POS
   mF1281_606.COMMITTEE1_RES = OldmF1281_606.COMMITTEE1_RES
   mF1281_606.COMMITTEE2_NAME = OldmF1281_606.COMMITTEE2_NAME
   mF1281_606.COMMITTEE2_POS = OldmF1281_606.COMMITTEE2_POS
   mF1281_606.COMMITTEE2_RES = OldmF1281_606.COMMITTEE2_RES
   mF1281_606.COMMITTEE3_NAME = OldmF1281_606.COMMITTEE3_NAME
   mF1281_606.COMMITTEE3_POS = OldmF1281_606.COMMITTEE3_POS
   mF1281_606.COMMITTEE3_RES = OldmF1281_606.COMMITTEE3_RES
   
   mF1281_606.f128_no = OldmF1281_606.f128_no
   mF1281_606.f128_date = OldmF1281_606.f128_date
   mF1281_606.CONSIGN_LOC = OldmF1281_606.CONSIGN_LOC
   mF1281_606.F020_id = OldmF1281_606.F020_id
   mF1281_606.F020_NO = OldmF1281_606.F020_NO
   mF1281_606.F020_DATE = OldmF1281_606.F020_DATE
   mF1281_606.PART_TYPE = OldmF1281_606.PART_TYPE
   mF1281_606.PART_REQ_ID = OldmF1281_606.PART_REQ_ID
   mF1281_606.DOC_NO = OldmF1281_606.DOC_NO
   mF1281_606.DOC_DATE = OldmF1281_606.DOC_DATE
   
   mF1281_606.SERVICE_PRIVATE_ID = OldmF1281_606.SERVICE_PRIVATE_ID
   mF1281_606.DOC_NO = OldmF1281_606.DOC_NO
   mF1281_606.START_DATE = OldmF1281_606.START_DATE
   mF1281_606.F1281_NO = OldmF1281_606.F1281_NO
   mF1281_606.F1281_DATE_P3 = OldmF1281_606.F1281_DATE_P3
   mF1281_606.EXPIRE_DATE_P2 = OldmF1281_606.EXPIRE_DATE_P2
   mF1281_606.CONSIGNEE_NAME = OldmF1281_606.CONSIGNEE_NAME
   mF1281_606.CONSIGNEE_POS = OldmF1281_606.CONSIGNEE_POS
   mF1281_606.CONSIGNEE_DATE = OldmF1281_606.CONSIGNEE_DATE
   mF1281_606.BUDGET_YEAR = OldmF1281_606.BUDGET_YEAR
   
   mF1281_606.DESC1 = OldmF1281_606.DESC1
   mF1281_606.CODE1 = OldmF1281_606.CODE1
   mF1281_606.DESC2 = OldmF1281_606.DESC2
   mF1281_606.CODE2 = OldmF1281_606.CODE2
   mF1281_606.DESC3 = OldmF1281_606.DESC3
   mF1281_606.CODE3 = OldmF1281_606.CODE3
   mF1281_606.DESC4 = OldmF1281_606.DESC4
   mF1281_606.CODE4 = OldmF1281_606.CODE4
   mF1281_606.DESC5 = OldmF1281_606.DESC5
   mF1281_606.CODE5 = OldmF1281_606.CODE5
   
   mF1281_606.DESC6 = OldmF1281_606.DESC6
   mF1281_606.CODE6 = OldmF1281_606.CODE6
   mF1281_606.DESC7 = OldmF1281_606.DESC7
   mF1281_606.CODE7 = OldmF1281_606.CODE7
   
   mF1281_606.DESC8 = OldmF1281_606.DESC8
   mF1281_606.DESC9 = OldmF1281_606.DESC9
   mF1281_606.CODE9 = OldmF1281_606.CODE9
   mF1281_606.DESC10 = OldmF1281_606.DESC10
   
   mF1281_606.APPR_SEQ = OldmF1281_606.APPR_SEQ
   mF1281_606.APPR_DATE = OldmF1281_606.APPR_DATE
   mF1281_606.DOC_STATUS = OldmF1281_606.DOC_STATUS
   mF1281_606.CREATE_USER = OldmF1281_606.CREATE_USER
   mF1281_606.CREATE_DATETIME = OldmF1281_606.CREATE_DATETIME
   mF1281_606.UPDATE_USER = OldmF1281_606.UPDATE_USER
   
   mF1281_606.UPDATE_DATETIME = OldmF1281_606.UPDATE_DATETIME
   
   mF1281_606.SUPPLIER_ID = OldmF1281_606.SUPPLIER_ID
   mF1281_606.SUPPLIER_CODE = OldmF1281_606.SUPPLIER_CODE
   mF1281_606.supplier_name = OldmF1281_606.supplier_name
   mF1281_606.VAT_TYPE = OldmF1281_606.VAT_TYPE
   mF1281_606.VAT_RATE = OldmF1281_606.VAT_RATE
   
   mF1281_606.MOF_DOC_NO = OldmF1281_606.MOF_DOC_NO
   mF1281_606.MOF_DOC_DATE = OldmF1281_606.MOF_DOC_DATE
   
   mF1281_606.AMOUNT5 = OldmF1281_606.AMOUNT5
   mF1281_606.AMOUNT6 = OldmF1281_606.AMOUNT6
   mF1281_606.AMOUNT62 = OldmF1281_606.AMOUNT62
   mF1281_606.AMOUNT7 = OldmF1281_606.AMOUNT7
   mF1281_606.AMOUNT72 = OldmF1281_606.AMOUNT72
   mF1281_606.AMOUNT73 = OldmF1281_606.AMOUNT73
   mF1281_606.AMOUNT74 = OldmF1281_606.AMOUNT74
   
   mF1281_606.DESC62 = OldmF1281_606.DESC62
   mF1281_606.DESC72 = OldmF1281_606.DESC72
   mF1281_606.DESC73 = OldmF1281_606.DESC73
   mF1281_606.DESC74 = OldmF1281_606.DESC74
    
   mF1281_606.CODE62 = OldmF1281_606.CODE62
   mF1281_606.CODE72 = OldmF1281_606.CODE72
   mF1281_606.CODE73 = OldmF1281_606.CODE73
   mF1281_606.CODE74 = OldmF1281_606.CODE74

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld_mF1281_606")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle

   OldtxtF101_NO = txtF101_NO.Text
   OldmskF101_DATE_P5 = mskF101_DATE_P5.Text
   OldtxtREQ_TYPE = txtREQ_TYPE.Text
   
   OldtxtBUDGET_YEAR_ = txtBUDGET_YEAR_.Text
   OldtxtPROCURE_METHOD = txtPROCURE_METHOD.Text
   OldtxtCOMMITTEE1_NAME = txtCOMMITTEE1_NAME.Text
   OldtxtCOMMITTEE1_POS = txtCOMMITTEE1_POS.Text
   OldtxtCOMMITTEE1_RES = txtCOMMITTEE1_RES.Text
   OldtxtCOMMITTEE2_NAME = txtCOMMITTEE2_NAME.Text
   OldtxtCOMMITTEE2_POS = txtCOMMITTEE2_POS.Text
   OldtxtCOMMITTEE2_RES = txtCOMMITTEE2_RES.Text
   OldtxtCOMMITTEE3_NAME = txtCOMMITTEE3_NAME.Text
   OldtxtCOMMITTEE3_POS = txtCOMMITTEE3_POS.Text
   OldtxtCOMMITTEE3_RES = txtCOMMITTEE3_RES.Text
   
   OldtxtF128_NO = txtF128_NO.Text
   OldmskF128_DATE_P4 = mskF128_DATE_P4.Text
   OldtxtCONSIGN_LOC = txtCONSIGN_LOC.Text
   
   
   
   OldtxtPART_TYPE = txtPART_TYPE.Text
   'OldtxtPART_REQ_ID = txtPART_REQ_ID
   'OldtxtDOC_NO = txtDoc_no.Text
   OldmskDATE_P6 = mskDATE_P6.Text
   
   'OldtxtSERVICE_PRIVATE_ID = txtSERVICE_PRIVATE_ID.Text
   'OldmskSTART_DATE = mskSTART_DATE.Text
   OldtxtF1281_NO = txtF1281_NO.Text
   OldmskF1281_DATE_P3 = mskF1281_DATE_P3.Text
   OldmskEXPIRE_DATE_P2 = mskEXPIRE_DATE_P2.Text
   OldtxtCONSIGNEE_NAME = txtCONSIGNEE_NAME.Text
   OldtxtCONSIGNEE_POS = txtCONSIGNEE_POS.Text
   OldmskCONSIGNEE_DATE_P1 = mskCONSIGNEE_DATE_P1.Text
   OldtxtBUDGET_YEAR = txtBUDGET_YEAR.Text
   
   Oldtxtdesc1 = txtDESC1.Text
   OldtxtCODE1 = txtCODE1.Text
   OldtxtDESC2 = txtDESC2.Text
   OldtxtCODE2 = txtCODE2.Text
   OldtxtDESC3 = txtDESC3.Text
   OldtxtCODE3 = txtCODE3.Text
   OldtxtDESC4 = txtDESC4.Text
   OldtxtCODE4 = txtCODE4.Text
   OldtxtDESC5 = txtDESC5.Text
   OldtxtCODE5 = txtCODE5.Text
   
   OldtxtDESC6 = txtDESC6.Text
   OldtxtCODE6 = txtCODE6.Text
   OldtxtDESC7 = txtDESC7.Text
   OldtxtCODE7 = txtCODE7.Text
   OldtxtDESC8 = txtDESC8.Text
   OldtxtDESC9 = txtDESC9.Text
   OldtxtCODE9 = txtCODE9.Text
   OldtxtDESC10 = txtDESC10.Text
   
   OldtxtAPPR_SEQ = txtAPPR_SEQ.Text
   OldmskAPPR_DATE_P2 = mskAPPR_DATE_P2.Text
   'OldtxtDOC_STATUS = txtDOC_STATUS.Text
   OldtxtCREATE_USER = txtCREATE_USER.Text
   OldtxtCREATE_DATETIME = txtCREATE_DATETIME.Text
   OldtxtUPDATE_USER = txtUPDATE_USER.Text
   OldtxtUPDATE_DATETIME = txtUPDATE_DATETIME.Text
   
   OldtxtMOF_DOC_NO = txtMOF_DOC_NO.Text
   OldmskMOF_DOC_DATE = mskMOF_DOC_DATE.Text
   
   OldtxtAMOUNT5 = txtAMOUNT5.Text
   OldtxtAMOUNT6 = txtAMOUNT6.Text
   OldtxtAMOUNT62 = txtAMOUNT62.Text
   OldtxtAMOUNT7 = txtAMOUNT7.Text
   OldtxtAMOUNT72 = txtAMOUNT72.Text
   OldtxtAMOUNT73 = txtAMOUNT73.Text
   OldtxtAMOUNT74 = txtAMOUNT74.Text
   
   OldtxtDESC62 = txtDESC62.Text
   OldtxtDESC72 = txtDESC72.Text
   OldtxtDESC73 = txtDESC73.Text
   OldtxtDESC74 = txtDESC74.Text
    
   OldtxtCODE62 = txtCODE62.Text
   OldtxtCODE72 = txtCODE72.Text
   OldtxtCODE73 = txtCODE73.Text
   OldtxtCODE74 = txtCODE74.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld()
On Error GoTo ErrHandle


   txtF101_NO.Text = OldtxtF101_NO
   mskF101_DATE_P5.Text = OldmskF101_DATE_P5
   txtREQ_TYPE.Text = OldtxtREQ_TYPE
   txtBUDGET_YEAR_.Text = OldtxtBUDGET_YEAR_
   txtPROCURE_METHOD.Text = OldtxtPROCURE_METHOD
   txtCOMMITTEE1_NAME.Text = OldtxtCOMMITTEE1_NAME
   txtCOMMITTEE1_POS.Text = OldtxtCOMMITTEE1_POS
   txtCOMMITTEE1_RES.Text = OldtxtCOMMITTEE1_RES
   txtCOMMITTEE2_NAME.Text = OldtxtCOMMITTEE2_NAME
   txtCOMMITTEE2_POS.Text = OldtxtCOMMITTEE2_POS
   txtCOMMITTEE2_RES.Text = OldtxtCOMMITTEE2_RES
   txtCOMMITTEE3_NAME.Text = OldtxtCOMMITTEE3_NAME
   txtCOMMITTEE3_POS.Text = OldtxtCOMMITTEE3_POS
   txtCOMMITTEE3_RES.Text = OldtxtCOMMITTEE3_RES
   
   txtF128_NO.Text = OldtxtF128_NO
   mskF128_DATE_P4.Text = OldmskF128_DATE_P4
   txtCONSIGN_LOC.Text = OldtxtCONSIGN_LOC



   txtPART_TYPE.Text = OldtxtPART_TYPE

   mskDATE_P6.Text = OldmskDATE_P6
   
'   txtSERVICE_PRIVATE_ID.Text = OldtxtSERVICE_PRIVATE_ID
'   txtDoc_no.Text = OldtxtDOC_NO
'   mskSTART_DATE.Text = OldmskSTART_DATE
   txtF1281_NO.Text = OldtxtF1281_NO
   mskF1281_DATE_P3.Text = OldmskF1281_DATE_P3
   mskEXPIRE_DATE_P2.Text = OldmskEXPIRE_DATE_P2
   txtCONSIGNEE_NAME.Text = OldtxtCONSIGNEE_NAME
   txtCONSIGNEE_POS.Text = OldtxtCONSIGNEE_POS
   mskCONSIGNEE_DATE_P1.Text = OldmskCONSIGNEE_DATE_P1
   txtBUDGET_YEAR.Text = OldtxtBUDGET_YEAR
   
   txtDESC1.Text = Oldtxtdesc1
   txtCODE1.Text = OldtxtCODE1
   txtDESC2.Text = OldtxtDESC2
   txtCODE2.Text = OldtxtCODE2
   txtDESC3.Text = OldtxtDESC3
   txtCODE3.Text = OldtxtCODE3
   txtDESC4.Text = OldtxtDESC4
   txtCODE4.Text = OldtxtCODE4
   txtDESC5.Text = OldtxtDESC5
   txtCODE5.Text = OldtxtCODE5
   
   txtDESC6.Text = OldtxtDESC6
   txtCODE6.Text = OldtxtCODE6
   txtDESC7.Text = OldtxtDESC7
   txtCODE7.Text = OldtxtCODE7
   
   txtDESC8.Text = OldtxtDESC8
   txtDESC9.Text = OldtxtDESC9
   txtCODE9.Text = OldtxtCODE9
   txtDESC10.Text = OldtxtDESC10
   
   txtAPPR_SEQ.Text = OldtxtAPPR_SEQ
   mskAPPR_DATE_P2.Text = OldmskAPPR_DATE_P2
'   txtDOC_STATUS.Text = OldtxtDOC_STATUS
   txtCREATE_USER.Text = OldtxtCREATE_USER
   txtCREATE_DATETIME.Text = OldtxtCREATE_DATETIME
   txtUPDATE_USER.Text = OldtxtUPDATE_USER
   
   txtUPDATE_DATETIME.Text = OldtxtUPDATE_DATETIME
   
   txtMOF_DOC_NO.Text = OldtxtMOF_DOC_NO
   mskMOF_DOC_DATE.Text = OldmskMOF_DOC_DATE
   
   txtAMOUNT5.Text = OldtxtAMOUNT5
   txtAMOUNT6.Text = OldtxtAMOUNT6
   txtAMOUNT62.Text = OldtxtAMOUNT62
   txtAMOUNT7.Text = OldtxtAMOUNT7
   txtAMOUNT72.Text = OldtxtAMOUNT72
   txtAMOUNT73.Text = OldtxtAMOUNT73
   txtAMOUNT74.Text = OldtxtAMOUNT74
   
   txtDESC62.Text = OldtxtDESC62
   txtDESC72.Text = OldtxtDESC72
   txtDESC73.Text = OldtxtDESC73
   txtDESC74.Text = OldtxtDESC74
    
   txtCODE62.Text = OldtxtCODE62
   txtCODE72.Text = OldtxtCODE72
   txtCODE73.Text = OldtxtCODE73
   txtCODE74.Text = OldtxtCODE74

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearOld()
On Error GoTo ErrHandle

   OldtxtF128_ID = ""
   OldtxtORG_ID = ""
   OldtxtORG_CODE = ""
   OldtxtORG_NAME = ""
   OldtxtBUDGET_TYPE = ""
   OldtxtF101_ID = ""
   OldtxtF101_NO = ""
   OldmskF101_DATE_P5 = gConstMskDate
   OldtxtREQ_TYPE = ""
   OldtxtPROCURE_TYPE = ""
   
   OldtxtPROCURE_METHOD = ""
   OldtxtCOMMITTEE1_NAME = ""
   OldtxtCOMMITTEE1_POS = ""
   OldtxtCOMMITTEE1_RES = ""
   OldtxtCOMMITTEE2_NAME = ""
   OldtxtCOMMITTEE2_POS = ""
   OldtxtCOMMITTEE2_RES = ""
   OldtxtCOMMITTEE3_NAME = ""
   OldtxtCOMMITTEE3_POS = ""
   OldtxtCOMMITTEE3_RES = ""
   
   OldtxtF128_NO = ""
   OldmskF128_DATE_P4 = gConstMskDate
   OldtxtCONSIGN_LOC = ""
   OldtxtF020_ID = ""
   OldtxtF020_NO = ""
   OldmskF020_DATE = gConstMskDate
   OldtxtPART_TYPE = ""
   OldtxtPART_REQ_ID = ""
   OldtxtDOC_NO = ""
   OldmskDATE_P6 = gConstMskDate
   
   OldtxtSERVICE_PRIVATE_ID = ""
   OldmskSTART_DATE = gConstMskDate
   OldtxtF1281_NO = ""
   OldmskF1281_DATE_P3 = gConstMskDate
   OldmskEXPIRE_DATE_P2 = gConstMskDate
   OldtxtCONSIGNEE_NAME = ""
   OldtxtCONSIGNEE_POS = ""
   OldmskCONSIGNEE_DATE_P1 = gConstMskDate
   OldtxtBUDGET_YEAR = ""
   
   Oldtxtdesc1 = ""
   OldtxtCODE1 = ""
   OldtxtDESC2 = ""
   OldtxtCODE2 = ""
   OldtxtDESC3 = ""
   OldtxtCODE3 = ""
   OldtxtDESC4 = ""
   OldtxtCODE4 = ""
   OldtxtDESC5 = ""
   OldtxtCODE5 = ""
   
   OldtxtDESC6 = ""
   OldtxtCODE6 = ""
   OldtxtDESC7 = ""
   OldtxtCODE7 = ""
   
   OldtxtDESC8 = ""
   OldtxtDESC9 = ""
   OldtxtCODE9 = ""
   OldtxtDESC10 = ""
   
   OldtxtAPPR_SEQ = ""
   OldmskAPPR_DATE_P2 = gConstMskDate
   OldtxtDOC_STATUS = ""
   OldtxtCREATE_USER = ""
   OldtxtCREATE_DATETIME = ""
   OldtxtUPDATE_USER = ""
   
   OldtxtUPDATE_DATETIME = ""

   OldtxtMOF_DOC_NO = ""
   OldmskMOF_DOC_DATE = gConstMskDate
   
   OldtxtAMOUNT5 = ""
   OldtxtAMOUNT6 = ""
   OldtxtAMOUNT62 = ""
   OldtxtAMOUNT7 = ""
   OldtxtAMOUNT72 = ""
   OldtxtAMOUNT73 = ""
   OldtxtAMOUNT74 = ""
   
   OldtxtDESC62 = ""
   OldtxtDESC72 = ""
   OldtxtDESC73 = ""
   OldtxtDESC74 = ""
    
   OldtxtCODE62 = ""
   OldtxtCODE72 = ""
   OldtxtCODE73 = ""
   OldtxtCODE74 = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtCREATE_USER.Locked = True
   txtCREATE_USER.Enabled = False
   txtCREATE_DATETIME.Locked = True
   txtCREATE_DATETIME.Enabled = False
   txtUPDATE_USER.Locked = True
   txtUPDATE_USER.Enabled = False
   txtUPDATE_DATETIME.Locked = True
   txtUPDATE_DATETIME.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        Case Initial
            For Each obj In Me
               If TypeOf obj Is SmartTextBox And obj.Name <> "txtF1281_NO" Then
                  obj.Locked = True
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = False
               End If
            Next obj

            cmdSearchF128.Enabled = False
            cmdSearchF128.Visible = False
            
            txtF1281_NO.Enabled = True
            txtF1281_NO.Locked = False
            
            mskEXPIRE_DATE_P2.Enabled = False
            mskF1281_DATE_P3.Enabled = False
            
            
            cmdDate(0).Enabled = False
            cmdDate(1).Enabled = False
            cmdDate(2).Enabled = False
            cmdDate(3).Enabled = False
            cmdDate(4).Enabled = False
            
            'cmdView.Enabled = True
            mskMOF_DOC_DATE.Enabled = False
            mskGfDate.Enabled = False
            mskF101_DATE_P5.Enabled = False
            mskF128_DATE_P4.Enabled = False
            mskDATE_P6.Enabled = False
            txtFORM_TYPE.Enabled = False
            txtTotAmount.Enabled = False
            
            fraFine.Visible = False

        Case Add
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Locked = False
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = True
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = True
               End If
            Next obj
            
            If mImplementFlag = "Y" Or mF1281_606.F128_ID = "" Then
               If gCurrBudgetEquipType = "F" Then
                    txtPlanCode.Locked = True
                    txtFundCode.Locked = True
                    txtMoneyCode.Locked = True
                    txtActCode.Locked = True
               End If
            Else
               txtPlanCode.Locked = False
               txtFundCode.Locked = False
               txtMoneyCode.Locked = False
               txtActCode.Locked = False
            End If

            cmdSearchF128.Enabled = cBoolTag(cmdSearchF128.tag)
            cmdSearchF128.Visible = True
            mskEXPIRE_DATE_P2.Enabled = True
            mskF1281_DATE_P3.Enabled = False
            mskAPPR_DATE_P2.Enabled = True
            txtCONSIGN_LOC.Enabled = False
            txtFINE_AMOUNT.Enabled = False
            txtFINE_REMARK.Enabled = False
            cmdDate(0).Enabled = False
            cmdDate(1).Enabled = True
            cmdDate(2).Enabled = True
            cmdDate(3).Enabled = True
            cmdDate(4).Enabled = True
            cmdView.Enabled = False
            mskMOF_DOC_DATE.Enabled = True
            mskGfDate.Enabled = True
            mskF101_DATE_P5.Enabled = False
            mskF128_DATE_P4.Enabled = False
            mskDATE_P6.Enabled = False
            txtFORM_TYPE.Enabled = False
            txtF1281_NO.Locked = True

        Case edit
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Locked = False
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = True
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = True
               End If
            Next obj
            
            If mImplementFlag = "Y" Then
               If gCurrBudgetEquipType = "F" Then
                    txtPlanCode.Locked = True
                    txtFundCode.Locked = True
                    txtMoneyCode.Locked = True
                    txtActCode.Locked = True
               End If
            Else
               txtPlanCode.Locked = False
               txtFundCode.Locked = False
               txtMoneyCode.Locked = False
               txtActCode.Locked = False
            End If

            cmdSearchF128.Enabled = False
            cmdSearchF128.Visible = False

'            txtF1281_NO.Enabled = True
'            txtF1281_NO.Locked = False
             txtF1281_NO.Locked = True
            
            mskEXPIRE_DATE_P2.Enabled = True
            mskF1281_DATE_P3.Enabled = False
            
            
            cmdDate(0).Enabled = False
            cmdDate(1).Enabled = True
            cmdDate(2).Enabled = True
            cmdDate(3).Enabled = True
            cmdDate(4).Enabled = True
            
            txtPART_TYPE.Locked = False
            cmdView.Enabled = False
            mskMOF_DOC_DATE.Enabled = True
            mskGfDate.Enabled = True
            mskF101_DATE_P5.Enabled = False
            mskF128_DATE_P4.Enabled = False
            mskDATE_P6.Enabled = False
            txtFORM_TYPE.Enabled = False
            txtTotAmount.Enabled = False
            
        Case Ready
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Locked = True
               End If
               If TypeOf obj Is OptionButton Then
                  obj.Enabled = False
               End If
               If TypeOf obj Is CheckBox Then
                  obj.Enabled = False
               End If
            Next obj

            cmdSearchF128.Enabled = False
            cmdSearchF128.Visible = False
            
            txtF1281_NO.Enabled = True
            txtF1281_NO.Locked = False
            
            mskEXPIRE_DATE_P2.Enabled = False
            mskF1281_DATE_P3.Enabled = False
            

            cmdDate(0).Enabled = False
            cmdDate(1).Enabled = False
            cmdDate(2).Enabled = False
            cmdDate(3).Enabled = False
            cmdDate(4).Enabled = False
            
            txtREQ_TYPE.Enabled = False
            txtPROCURE_METHOD.Enabled = False
            txtPART_TYPE.Locked = True
            txtF101_NO.Enabled = False
            txtF128_NO.Enabled = False
            txtNO.Enabled = False
            mskGfDate.Enabled = False
            mskF101_DATE_P5.Enabled = False
            mskF128_DATE_P4.Enabled = False
            mskDATE_P6.Enabled = False
            txtFORM_TYPE.Enabled = False
            
            cmdView.Enabled = cBoolTag(cmdSearch.tag)
            mskMOF_DOC_DATE.Enabled = False
            txtTotAmount.Enabled = False
       
        Case Else
            'MsgBox "NO CASE"

   End Select

BEFORE_EXIT:
   Call ForeverLocked
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub

Private Function LoadData_128() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim tmpData As String
Dim sBudget_Type As String
Dim sOrg_ID As String
Dim sCode As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim strTEMP As String
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim sQUANTITY As String
Dim sPrice As String
Dim dblCOL_TOTAL_PRICE As Double
Dim sRefDocCount As Long

   LoadData_128 = False
   
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sBudget_Type = gCurrBudgetEquipType
   sOrg_ID = gUser.Org_ID
   
   If mF1281_606.f128_no <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F128_NO", mF1281_606.f128_no) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sOrg_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   End If
   
'###################################  CALL SERVICE  ####################################'
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_GetF128", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E6_GetF128" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E6_GetF128", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

   '#################### OUTPUT ######################
   
   mF1281_606.F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
   mF1281_606.F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
   mF1281_606.Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
   mF1281_606.Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE")
   mF1281_606.Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
   mF1281_606.BUDGET_TYPE = gSASc.SASDGetValue(rcode, "BUDGET_TYPE")
   mF1281_606.f128_no = gSASc.SASDGetValue(rcode, "F128_NO")
   mF1281_606.f128_date = gSASc.SASDGetValue(rcode, "F128_DATE")
   mF1281_606.Req_Type = gSASc.SASDGetValue(rcode, "REQ_TYPE")
   mF1281_606.PROCURE_METHOD = gSASc.SASDGetValue(rcode, "PROCURE_METHOD")
   mF1281_606.PROCURE_METHOD_DESC = gSASc.SASDGetValue(rcode, "PROCURE_METHOD_DESC")
      
   mF1281_606.CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
   mF1281_606.DOC_STATUS = gSASc.SASDGetValue(rcode, "DOC_STATUS")
   mF1281_606.VAT_TYPE = gSASc.SASDGetValue(rcode, "VAT_TYPE")
   mF1281_606.VAT_RATE = gSASc.SASDGetValue(rcode, "VAT_RATE")
   mF1281_606.PROCURE_TYPE = gSASc.SASDGetValue(rcode, "PROCURE_TYPE")
   mF1281_606.SUPPLIER_ID = gSASc.SASDGetValue(rcode, "SUPPLIER_ID")
   mF1281_606.SUPPLIER_CODE = gSASc.SASDGetValue(rcode, "SUPPLIER_CODE")
   mF1281_606.supplier_name = gSASc.SASDGetValue(rcode, "SUPPLIER_NAME")
   mF1281_606.PART_TYPE = gSASc.SASDGetValue(rcode, "PART_TYPE")

   txtF128_NO.Text = mF1281_606.f128_no
   txtF1281_NO.Text = mF1281_606.f128_no
   
   If ChangeFormatDate(mF1281_606.f128_date) <> gConstMskDate Then
      mskF128_DATE_P4.Text = ThaiDate(ChangeFormatDate(mF1281_606.f128_date))
      mskF1281_DATE_P3.Text = ThaiDate(ChangeFormatDate(mF1281_606.f128_date))
   Else
      mskF128_DATE_P4.Text = ChangeFormatDate(mF1281_606.f128_date)
      mskF1281_DATE_P3.Text = ChangeFormatDate(mF1281_606.f128_date)
   End If
   
   txtREQ_TYPE.Text = Get_Return_Value_Name("REQ_TYPE", mF1281_606.Req_Type)
   txtPROCURE_METHOD.Text = mF1281_606.PROCURE_METHOD_DESC
      
   txtCONSIGN_LOC.Text = mF1281_606.CONSIGN_LOC
   txtPART_TYPE.Text = Trim$(mF1281_606.PART_TYPE)

   '#################### OPTION #######################
mF1281_606.DOC_NO = ""
   mF1281_606.DOC_DATE = ""
   mF1281_606.F020_NO = ""
   mF1281_606.F020_DATE = ""
   mF1281_606.START_DATE = ""
   mF1281_606.REF_DOC_TYPE = ""
   txtFORM_TYPE.Text = ""
   
   sRefDocCount = val(SASDGetValue(gSASc, rcode, "REF_DOC_NO_COUNT"))
   
   For i = 0 To sRefDocCount - 1
      Select Case mF1281_606.PROCURE_TYPE
         Case gProcureType.IntOrg

            If Len(mF1281_606.DOC_NO) <> 0 Then mF1281_606.DOC_NO = mF1281_606.DOC_NO & ", "
            mF1281_606.DOC_NO = mF1281_606.DOC_NO & SASDGetValue_Array(gSASc, rcode, "REF_DOC_NO", i)

            If Len(mF1281_606.DOC_DATE) <> 0 Then mF1281_606.DOC_DATE = mF1281_606.DOC_DATE & ", "
            mF1281_606.DOC_DATE = mF1281_606.DOC_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "REF_DOC_DATE", i))

           mF1281_606.REF_DOC_TYPE = SASDGetValue_Array(gSASc, rcode, "REF_DOC_TYPE", i)
         
         Case gProcureType.OverOrg

            If Len(mF1281_606.F020_NO) <> 0 Then mF1281_606.F020_NO = mF1281_606.F020_NO & ", "
            mF1281_606.F020_NO = mF1281_606.F020_NO & SASDGetValue_Array(gSASc, rcode, "REF_DOC_NO", i)

            If Len(mF1281_606.F020_DATE) <> 0 Then mF1281_606.F020_DATE = mF1281_606.F020_DATE & ", "
            mF1281_606.F020_DATE = mF1281_606.F020_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "REF_DOC_DATE", i))
            
            mF1281_606.REF_DOC_TYPE = SASDGetValue_Array(gSASc, rcode, "REF_DOC_TYPE", i)
         Case gProcureType.Private

            If Len(mF1281_606.DOC_NO) <> 0 Then mF1281_606.DOC_NO = mF1281_606.DOC_NO & ", "
            mF1281_606.DOC_NO = mF1281_606.DOC_NO & SASDGetValue_Array(gSASc, rcode, "REF_DOC_NO", i)

            If Len(mF1281_606.START_DATE) <> 0 Then mF1281_606.START_DATE = mF1281_606.START_DATE & ", "
            mF1281_606.START_DATE = mF1281_606.START_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "REF_DOC_DATE", i))

           mF1281_606.REF_DOC_TYPE = SASDGetValue_Array(gSASc, rcode, "REF_DOC_TYPE", i)

      End Select
   Next i

   Select Case mF1281_606.PROCURE_TYPE
      Case gProcureType.IntOrg
         If Len(mF1281_606.DOC_NO) <> 0 Then
            txtFORM_TYPE.Text = mF1281_606.REF_DOC_TYPE
            txtNO.Text = mF1281_606.DOC_NO
            mskDATE_P6.Text = mF1281_606.DOC_DATE
         End If

      Case gProcureType.OverOrg
         If Len(mF1281_606.F020_NO) <> 0 Then
             txtFORM_TYPE.Text = mF1281_606.REF_DOC_TYPE
            txtNO.Text = mF1281_606.F020_NO
            mskDATE_P6.Text = mF1281_606.F020_DATE
         End If

      Case gProcureType.Private
         If Len(mF1281_606.DOC_NO) <> 0 Then
            txtFORM_TYPE.Text = mF1281_606.REF_DOC_TYPE
            txtNO.Text = mF1281_606.DOC_NO
            mskDATE_P6.Text = mF1281_606.START_DATE
         End If
   End Select

'-----------------------------------------------------------------------------------------------

Dim cls As clsPipeData
Dim lngSout As Long
Dim lngRowCount As Long
   
   tmpData = ""
   lngSout = rcode
   lngRowCount = SASDGetValue(gSASc, lngSout, "ACC_TABLE_RCNT")
   mImplementFlag = SASDGetValue(gSASc, lngSout, "ACC_IMPLEMENT_FLAG")
   
   ReDim pData(GDCOL.C_COUNT) As String
   
   Set cls = New clsPipeData
   With cls
   
      If Not .init(gSASc, ColumnPipe, lngRowCount, GDCOL.C_COUNT, lngSout) Then
         txtPlanCode.Text = "" 'แผนงาน
         txtFundCode.Text = "" 'งาน/โครงการ
         txtMoneyCode.Text = ""
         txtActCode.Text = "" 'กิจกรรม

         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GDCOL.C_ACC_CODE, "A_ACC_CODE")
      Call .SetValue(GDCOL.C_ACC_NAME, "A_ACC_NAME")
      Call .SetValue(GDCOL.C_EXP_GROUP_NAME, "A_EXP_GROUP_NAME")
      
      Call .SetValue(GDCOL.C_FUND_CODE, "A_FUND_CODE")
      Call .SetValue(GDCOL.C_MONEY_CODE, "A_MONEY_CODE")
      Call .SetValue(GDCOL.C_PLAN_CODE, "A_PLAN_CODE")
      Call .SetValue(GDCOL.C_PROJECT_CODE, "A_PROJECT_CODE")
      
      Call .SetValue(GDCOL.C_RESERVE_AMT, "A_RESERVE_AMT")

         For i = 1 To lngRowCount
         
            pData(GDCOL.C_PLAN_CODE) = .GetValue(GDCOL.C_PLAN_CODE)
            pData(GDCOL.C_PROJECT_CODE) = .GetValue(GDCOL.C_PROJECT_CODE)
            pData(GDCOL.C_FUND_CODE) = .GetValue(GDCOL.C_FUND_CODE)
            pData(GDCOL.C_MONEY_CODE) = .GetValue(GDCOL.C_MONEY_CODE)
            
            tmpData = .GetValue(GDCOL.C_ACC_CODE)
            
            If (Len(pData(GDCOL.C_ACC_CODE) & tmpData) + IIf(i > 1, 1, 0)) > MAX_ACT_CODE Then
               tmpData = ""
            End If
         
            If pData(GDCOL.C_ACC_CODE) <> "" And tmpData <> "" Then
               pData(GDCOL.C_ACC_CODE) = pData(GDCOL.C_ACC_CODE) & ","
            End If
            
            pData(GDCOL.C_ACC_CODE) = pData(GDCOL.C_ACC_CODE) & tmpData
               
         Next i
         
         txtPlanCode.Text = pData(GDCOL.C_PLAN_CODE) 'แผนงาน
         txtFundCode.Text = pData(GDCOL.C_FUND_CODE) 'งาน/โครงการ
         txtMoneyCode.Text = pData(GDCOL.C_MONEY_CODE)
         txtActCode.Text = pData(GDCOL.C_ACC_CODE) 'กิจกรรม
         
      End With

'-----------------------------------------------------------------------------------------------

   LoadData_128 = True

BEFORE_EXIT:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_128")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'############################## SelectData #################################'
Private Sub SelectData()
On Error GoTo ErrHandle

       
'      If mF1281_606.F128_DATE = "" Then
'         mskF128_DATE_P4.Text = gConstMskDate
'      Else
'         mskF128_DATE_P4.Text = mF1281_606.F128_DATE
'      End If
      
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ChangeFormatDate(ByVal strTEMP As String) As String
On Error GoTo ErrHandle

   If Trim$(strTEMP) <> "" Then
      ChangeFormatDate = Trim$(strTEMP)
   Else
      ChangeFormatDate = gConstMskDate
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeFormatDate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Get_Return_Value_Name(ByVal pName As String, ByVal pValue As String) As String
On Error GoTo ErrHandle
Dim sValue As String
   
   sValue = Trim$(pValue)
   
   Select Case pName
   
      'REQ_TYPE
      Case "REQ_TYPE"
         'R,S
         If (sValue = gFlagForRepair.Repair) Or (sValue = gFlagForRepair.Stock) Then
            Get_Return_Value_Name = "จัดซื้อ"
         'P
         ElseIf (sValue = gFlagForRepair.Private) Then
            Get_Return_Value_Name = "จัดจ้าง"
         Else
            Get_Return_Value_Name = ""
         End If
         
      'PROCURE_METHOD
      Case "PROCURE_METHOD"
         If (sValue = "D") Then
            Get_Return_Value_Name = "ตกลงราคา"
         ElseIf (sValue = "Q") Then
            Get_Return_Value_Name = "สอบราคา"
         ElseIf (sValue = "S") Then
            Get_Return_Value_Name = "กรณีพิเศษ"
         ElseIf (sValue = "P") Then
            Get_Return_Value_Name = "ประกวดราคาด้วยวิธีการทางอิเล็กทรอนิกส์"
         Else
            Get_Return_Value_Name = ""
         End If
      'ELSE
      Case Else
         Get_Return_Value_Name = pValue
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Return_Value_Name")
   Err.Raise gErrhandler.LastErrNo, "SASDGetValue_Array", gErrhandler.LastErrMsg
End Function
'#################################### MySaveCilck ##########################################'
Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle

   MySaveClick = False
   
   If mF1281_606.F128_ID = "" Then
      Call MsgBox("กรุณาเลือกข้อมูลเอกสาร พ.1-28", vbExclamation, MSG_TITLE_EXCLAMATION)
      If cmdSearchF128.Enabled Then
         mLock.UnlockUI
         cmdSearchF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not Validate_Sequence_Date Then GoTo BEFORE_EXIT
        
   Select Case iMode
      Case Add
         If Not AddData Then
            GoTo BEFORE_EXIT
         Else
            Call LoadData
         End If
      Case edit
         If Not EditData Then
            GoTo BEFORE_EXIT
         End If
   End Select
   
   MySaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function


'#################################### AddData ##########################################'
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim j As Long
Dim lRows As Long

Dim sOrg_ID As String
Dim sBudget_Type As String
Dim sF128_ID As String
Dim sF1281_NO As String
Dim sF1281_DATE As String
Dim sEXPIRE_DATE As String
Dim sBUDGET_YEAR As String

Dim sUSER_NAME  As String
Dim sREMARK As String

Dim sMOF_DOC_NO As String
Dim sMOF_DOC_DATE As String
Dim sPart_type As String

Dim sDESC1 As String
Dim sCODE1 As String
Dim sDESC2 As String
Dim sCODE2 As String
Dim sDESC3 As String
Dim sCODE3 As String
Dim sDESC4 As String
Dim sCODE4 As String
Dim sDESC5 As String
Dim sCODE5 As String
Dim sDESC6 As String
Dim sCODE6 As String
Dim sDESC7 As String
Dim sCODE7 As String
Dim sDESC8 As String
Dim sCODE9 As String
Dim sDESC9 As String
Dim sDESC10 As String
Dim sAMOUNT5 As String
Dim sAMOUNT6 As String
Dim sAMOUNT62 As String
Dim sAMOUNT7 As String
Dim sAMOUNT72 As String
Dim sAMOUNT73 As String
Dim sAMOUNT74 As String
Dim sCODE62 As String
Dim sCODE72 As String
Dim sCODE73 As String
Dim sCODE74 As String
Dim sDESC62 As String
Dim sDESC72 As String
Dim sDESC73 As String
Dim sDESC74 As String
Dim sAPPR_SEQ As String
Dim sAPPR_DATE As String

Dim sPlanName As String
Dim sPlanCode As String
Dim sFundCode As String
Dim sMoneyCode As String
Dim sRelateBudgetCode As String
Dim sActName As String
Dim sActCode As String
Dim sBudgetName As String
Dim sBudgetCode As String
Dim sFundReserveNo As String
Dim sGfNO As String
Dim sTotalAmount As String
Dim sGfDate As String
Dim sPoNo As String
Dim sFineStatus As String
Dim sDebitStatus As String
Dim sNewFlag As String



   AddData = False

   pSASD = gSASc.SASDAlloc
   
   sF128_ID = Trim$(mF1281_606.F128_ID)
   sF1281_NO = Trim$(txtF1281_NO.Text)
   sF1281_DATE = DateDMY2YMD(Trim$(mskF1281_DATE_P3.Text))
   sEXPIRE_DATE = DateDMY2YMD(Trim$(mskEXPIRE_DATE_P2.Text))
   sBUDGET_YEAR = Trim$(txtBUDGET_YEAR.Text)
   
   sFineStatus = "N"
   sDebitStatus = "N"
   sNewFlag = "Y"
   
   

   
   sDESC1 = Trim$(txtDESC1.Text)
   sCODE1 = Trim$(txtCODE1.Text)
   sDESC2 = Trim$(txtDESC2.Text)
   sCODE2 = Trim$(txtCODE2.Text)
   sDESC3 = Trim$(txtDESC3.Text)
   sCODE3 = Trim$(txtCODE3.Text)
   sDESC4 = Trim$(txtDESC4.Text)
   sCODE4 = Trim$(txtCODE4.Text)
   sDESC5 = Trim$(txtDESC5.Text)
   sCODE5 = Trim$(txtCODE5.Text)
   sDESC6 = Trim$(txtDESC6.Text)
   sCODE6 = Trim$(txtCODE6.Text)
   sDESC7 = Trim$(txtDESC7.Text)
   sCODE7 = Trim$(txtCODE7.Text)
   'sDESC8 = Trim$(txtDESC8.Text)
   sDESC8 = Format_Number(Trim$(txtDESC8.Text), 2, False)

   sDESC9 = Trim$(txtDESC9.Text)
   sCODE9 = Trim$(txtCODE9.Text)
   If Trim$(txtDESC10.Text) <> "" Then
      sDESC10 = Format_Number(Trim$(txtDESC10.Text), 0, False)
   Else
      sDESC10 = ""
   End If

   
   sAPPR_SEQ = Trim$(txtAPPR_SEQ.Text)
   If Trim$(mskAPPR_DATE_P2.Text) <> gConstMskDate Then
      sAPPR_DATE = DateDMY2YMD(Trim$(mskAPPR_DATE_P2.Text))
   Else
      sAPPR_DATE = ""
   End If
   sBudget_Type = gCurrBudgetEquipType
   sOrg_ID = gUser.Org_ID
   sUSER_NAME = gUser.UserName
   sREMARK = Trim$(txtREMARK.Text)
   
   '28/07/04
   sPart_type = Trim$(txtPART_TYPE.Text)
   sMOF_DOC_NO = Trim$(txtMOF_DOC_NO.Text)
   If Trim$(mskMOF_DOC_DATE.Text) <> gConstMskDate Then
      sMOF_DOC_DATE = DateDMY2YMD(Trim$(mskMOF_DOC_DATE.Text))
   Else
      sMOF_DOC_DATE = ""
   End If
   '28/07/04
   
   '03/12/04
   sDESC62 = Trim$(txtDESC62.Text)
   sDESC72 = Trim$(txtDESC72.Text)
   sDESC73 = Trim$(txtDESC73.Text)
   sDESC74 = Trim$(txtDESC74.Text)

   sCODE62 = Trim$(txtCODE62.Text)
   sCODE72 = Trim$(txtCODE72.Text)
   sCODE73 = Trim$(txtCODE73.Text)
   sCODE74 = Trim$(txtCODE74.Text)

   sAMOUNT5 = Format_Number(Trim$(txtAMOUNT5.Text), 2, False)
   sAMOUNT6 = Format_Number(Trim$(txtAMOUNT6.Text), 2, False)
   sAMOUNT62 = Format_Number(Trim$(txtAMOUNT62.Text), 2, False)
   sAMOUNT7 = Format_Number(Trim$(txtAMOUNT7.Text), 2, False)
   sAMOUNT72 = Format_Number(Trim$(txtAMOUNT72.Text), 2, False)
   sAMOUNT73 = Format_Number(Trim$(txtAMOUNT73.Text), 2, False)
   sAMOUNT74 = Format_Number(Trim$(txtAMOUNT74.Text), 2, False)
   '03/12/04

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_ID", sF128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F1281_NO", sF1281_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F1281_DATE", sF1281_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EXPIRE_DATE", sEXPIRE_DATE) Then GoTo BEFORE_EXIT
   If sBUDGET_YEAR <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   End If
   
   sPlanName = Trim$(txtPlanName.Text)
   If sPlanName <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PLAN_NAME", sPlanName) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "DEBIT_STATUS", sDebitStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FINE_STATUS", sFineStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "NEW_FLAG", sNewFlag) Then GoTo BEFORE_EXIT
   
   sPlanCode = Trim$(txtPlanCode.Text)
   If sPlanCode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PLAN_CODE", sPlanCode) Then GoTo BEFORE_EXIT
   End If
   
   sFundCode = Trim$(txtFundCode.Text)
   If sFundCode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FUND_CODE", sFundCode) Then GoTo BEFORE_EXIT
   End If
   
   sMoneyCode = Trim$(txtMoneyCode.Text)
   If sMoneyCode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MONEY_CODE", sMoneyCode) Then GoTo BEFORE_EXIT
   End If
   
   sActName = Trim$(txtActName.Text)
   If sActName <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ACT_NAME", sActName) Then GoTo BEFORE_EXIT
   End If
   
   sActCode = Trim$(txtActCode.Text)
   If sActCode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ACT_CODE", sActCode) Then GoTo BEFORE_EXIT
   End If
   
   sBudgetName = Trim$(txtBudgetName.Text)
   If sPlanName <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_NAME", sBudgetName) Then GoTo BEFORE_EXIT
   End If
   
   sBudgetCode = Trim$(txtBudgetCode.Text)
   If sBudgetCode <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_CODE", sBudgetCode) Then GoTo BEFORE_EXIT
   End If
   
   sFundReserveNo = Trim$(txtFundReserveNo.Text)
   If sFundReserveNo <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RESERVE_NO", sFundReserveNo) Then GoTo BEFORE_EXIT
   End If
   
   sGfNO = Trim$(txtGfNo.Text)
   If sGfNO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "GF_NO", sGfNO) Then GoTo BEFORE_EXIT
   End If
   
   sTotalAmount = Format_Number(Trim$(txtTotAmount.Text), 2, False)
   If sTotalAmount <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "TOTAL_AMOUNT", sTotalAmount) Then GoTo BEFORE_EXIT
   End If
   
   sPoNo = Trim$(txtPoNo.Text)
   If sPoNo <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PO_NO", sPoNo) Then GoTo BEFORE_EXIT
   End If
   
   If mskGfDate.Text <> gConstMskDate Then
      sGfDate = DateDMY2YMD(Trim$(mskGfDate.Text))
   End If
   
   If sGfDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "GF_DATE", sGfDate) Then GoTo BEFORE_EXIT
   End If
   
   
   '28/07/04
   If sPart_type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE", sPart_type) Then GoTo BEFORE_EXIT
   End If
   If sMOF_DOC_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MOF_DOC_NO", sMOF_DOC_NO) Then GoTo BEFORE_EXIT
   End If
   If sMOF_DOC_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MOF_DOC_DATE", sMOF_DOC_DATE) Then GoTo BEFORE_EXIT
   End If
   '28/07/04
   
   If sDESC1 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC1", sDESC1) Then GoTo BEFORE_EXIT
   End If
   If sCODE1 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE1", sCODE1) Then GoTo BEFORE_EXIT
   End If
   If sDESC2 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC2", sDESC2) Then GoTo BEFORE_EXIT
   End If
   If sCODE2 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE2", sCODE2) Then GoTo BEFORE_EXIT
   End If
   If sDESC3 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC3", sDESC3) Then GoTo BEFORE_EXIT
   End If
   If sCODE3 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE3", sCODE3) Then GoTo BEFORE_EXIT
   End If
   If sDESC4 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC4", sDESC4) Then GoTo BEFORE_EXIT
   End If
   If sCODE4 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE4", sCODE4) Then GoTo BEFORE_EXIT
   End If
   If sDESC5 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC5", sDESC5) Then GoTo BEFORE_EXIT
   End If
   If sCODE5 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE5", sCODE5) Then GoTo BEFORE_EXIT
   End If
   If sDESC6 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC6", sDESC6) Then GoTo BEFORE_EXIT
   End If
   If sCODE6 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE6", sCODE6) Then GoTo BEFORE_EXIT
   End If
   If sDESC7 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC7", sDESC7) Then GoTo BEFORE_EXIT
   End If
   If sCODE7 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE7", sCODE7) Then GoTo BEFORE_EXIT
   End If
   If sDESC8 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC8", sDESC8) Then GoTo BEFORE_EXIT
   End If

   If sDESC9 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC9", sDESC9) Then GoTo BEFORE_EXIT
   End If
   If sCODE9 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE9", sCODE9) Then GoTo BEFORE_EXIT
   End If
   If sDESC10 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC10", sDESC10) Then GoTo BEFORE_EXIT
   End If

   If sAPPR_SEQ <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "APPR_SEQ", sAPPR_SEQ) Then GoTo BEFORE_EXIT
   End If
   If sAPPR_DATE <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "APPR_DATE", sAPPR_DATE) Then GoTo BEFORE_EXIT
   End If
   If sREMARK <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME ", sUSER_NAME) Then GoTo BEFORE_EXIT

   '03/12/04
   If sDESC62 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC62", sDESC62) Then GoTo BEFORE_EXIT
   End If
   If sDESC72 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC72", sDESC72) Then GoTo BEFORE_EXIT
   End If
   If sDESC73 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC73", sDESC73) Then GoTo BEFORE_EXIT
   End If
   If sDESC74 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DESC74", sDESC74) Then GoTo BEFORE_EXIT
   End If

   If sCODE62 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE62", sCODE62) Then GoTo BEFORE_EXIT
   End If
   If sCODE72 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE72", sCODE72) Then GoTo BEFORE_EXIT
   End If
   If sCODE73 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE73", sCODE73) Then GoTo BEFORE_EXIT
   End If
   If sCODE74 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CODE74", sCODE74) Then GoTo BEFORE_EXIT
   End If

   If sAMOUNT5 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMOUNT5", Format_Number(sAMOUNT5, 2, False)) Then GoTo BEFORE_EXIT
   End If
   If sAMOUNT6 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMOUNT6", Format_Number(sAMOUNT6, 2, False)) Then GoTo BEFORE_EXIT
   End If
   If sAMOUNT62 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMOUNT62", Format_Number(sAMOUNT62, 2, False)) Then GoTo BEFORE_EXIT
   End If
   If sAMOUNT7 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMOUNT7", Format_Number(sAMOUNT7, 2, False)) Then GoTo BEFORE_EXIT
   End If
   If sAMOUNT72 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMOUNT72", Format_Number(sAMOUNT72, 2, False)) Then GoTo BEFORE_EXIT
   End If
   If sAMOUNT73 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMOUNT73", Format_Number(sAMOUNT73, 2, False)) Then GoTo BEFORE_EXIT
   End If
   If sAMOUNT74 <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "AMOUNT74", Format_Number(sAMOUNT74, 2, False)) Then GoTo BEFORE_EXIT
   End If

'  ' CALL SERVICE E6_InsF128_1
'
'  ' ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   rcode = gSASc.CallService("E6_InsF128_1", pSASD, CALL_SERVICE_TIMEOUT)

   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E6_InsF128_1" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSASc, "E6_InsF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT



   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

'#################################### EditData ##########################################'
Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim j As Long
Dim lRows As Long

Dim sOrg_ID As String
Dim sBudget_Type As String
Dim sF128_ID As String
Dim sF1281_NO As String
Dim sF1281_DATE As String
Dim sEXPIRE_DATE As String
Dim sBUDGET_YEAR As String
Dim sDESC1 As String
Dim sCODE1 As String
Dim sDESC2 As String
Dim sCODE2 As String
Dim sDESC3 As String
Dim sCODE3 As String
Dim sDESC4 As String
Dim sCODE4 As String
Dim sDESC5 As String
Dim sCODE5 As String
Dim sDESC6 As String
Dim sCODE6 As String
Dim sDESC7 As String
Dim sCODE7 As String
Dim sDESC8 As String

Dim sDESC9 As String
Dim sCODE9 As String
Dim sDESC10 As String

Dim sAPPR_SEQ As String
Dim sAPPR_DATE As String
Dim sUSER_NAME  As String
Dim sREMARK As String

Dim sMOF_DOC_NO As String
Dim sMOF_DOC_DATE As String
Dim sPart_type As String

Dim sAMOUNT5 As String
Dim sAMOUNT6 As String
Dim sAMOUNT62 As String
Dim sAMOUNT7 As String
Dim sAMOUNT72 As String
Dim sAMOUNT73 As String
Dim sAMOUNT74 As String

Dim sCODE62 As String
Dim sCODE72 As String
Dim sCODE73 As String
Dim sCODE74 As String

Dim sDESC62 As String
Dim sDESC72 As String
Dim sDESC73 As String
Dim sDESC74 As String

Dim sPlanName As String
Dim sPlanCode As String
Dim sFundCode As String
Dim sMoneyCode As String
Dim sRelateBudgetCode As String
Dim sActName As String
Dim sActCode As String
Dim sBudgetName As String
Dim sBudgetCode As String
Dim sFundReserveNo As String
Dim sGfNO As String
Dim sTotalAmount As String
Dim sGfDate As String
Dim sPoNo As String
Dim sFineStatus As String
Dim sDebitStatus As String
Dim sNewFlag As String

   EditData = False
   sFineStatus = "N"
   sDebitStatus = "N"
   sNewFlag = "Y"
   sF128_ID = Trim$(mF1281_606.F128_ID)
   sF1281_NO = Trim$(txtF1281_NO.Text)
   sF1281_DATE = DateDMY2YMD(Trim$(mskF1281_DATE_P3.Text))
   sEXPIRE_DATE = DateDMY2YMD(Trim$(mskEXPIRE_DATE_P2.Text))
   
   sBUDGET_YEAR = Trim$(txtBUDGET_YEAR.Text)
   If sBUDGET_YEAR = "" Then sBUDGET_YEAR = Trim$(txtBUDGET_YEAR_.Text)
   
   

   sF128_ID = Trim$(mF1281_606.F128_ID)
   sF1281_NO = Trim$(txtF1281_NO.Text)
   sF1281_DATE = DateDMY2YMD(Trim$(mskF1281_DATE_P3.Text))
   sEXPIRE_DATE = DateDMY2YMD(Trim$(mskEXPIRE_DATE_P2.Text))

   sDESC1 = Trim$(txtDESC1.Text)
   sCODE1 = Trim$(txtCODE1.Text)
   sDESC2 = Trim$(txtDESC2.Text)
   sCODE2 = Trim$(txtCODE2.Text)
   sDESC3 = Trim$(txtDESC3.Text)
   sCODE3 = Trim$(txtCODE3.Text)
   sDESC4 = Trim$(txtDESC4.Text)
   sCODE4 = Trim$(txtCODE4.Text)
   sDESC5 = Trim$(txtDESC5.Text)
   sCODE5 = Trim$(txtCODE5.Text)
   sDESC6 = Trim$(txtDESC6.Text)
   sCODE6 = Trim$(txtCODE6.Text)
   sDESC7 = Trim$(txtDESC7.Text)
   sCODE7 = Trim$(txtCODE7.Text)
   'sDESC8 = Trim$(txtDESC8.Text)
   sDESC8 = Format_Number(Trim$(txtDESC8.Text), 2, False)
   
   sDESC9 = Trim$(txtDESC9.Text)
   sCODE9 = Trim$(txtCODE9.Text)
   If Trim$(txtDESC10.Text) <> "" Then
      sDESC10 = Format_Number(Trim$(txtDESC10.Text), 0, False)
   Else
      sDESC10 = ""
   End If
   
   '28/07/04
   sPart_type = Trim$(txtPART_TYPE.Text)
   sMOF_DOC_NO = Trim$(txtMOF_DOC_NO.Text)
   If Trim$(mskMOF_DOC_DATE.Text) <> gConstMskDate Then
      sMOF_DOC_DATE = DateDMY2YMD(Trim$(mskMOF_DOC_DATE.Text))
   Else
      sMOF_DOC_DATE = ""
   End If
   '28/07/04
   
   sAPPR_SEQ = Trim$(txtAPPR_SEQ.Text)
   If Trim$(mskAPPR_DATE_P2.Text) <> gConstMskDate Then
      sAPPR_DATE = DateDMY2YMD(Trim$(mskAPPR_DATE_P2.Text))
   Else
      sAPPR_DATE = ""
   End If
   
   sBudget_Type = gCurrBudgetEquipType
   sOrg_ID = gUser.Org_ID
   sUSER_NAME = gUser.UserName
   sREMARK = Trim$(txtREMARK.Text)
   
   '03/12/04
   sDESC62 = Trim$(txtDESC62.Text)
   sDESC72 = Trim$(txtDESC72.Text)
   sDESC73 = Trim$(txtDESC73.Text)
   sDESC74 = Trim$(txtDESC74.Text)
   
   sCODE62 = Trim$(txtCODE62.Text)
   sCODE72 = Trim$(txtCODE72.Text)
   sCODE73 = Trim$(txtCODE73.Text)
   sCODE74 = Trim$(txtCODE74.Text)
   
   sAMOUNT5 = Format_Number(Trim$(txtAMOUNT5.Text), 2, False)
   sAMOUNT6 = Format_Number(Trim$(txtAMOUNT6.Text), 2, False)
   sAMOUNT62 = Format_Number(Trim$(txtAMOUNT62.Text), 2, False)
   sAMOUNT7 = Format_Number(Trim$(txtAMOUNT7.Text), 2, False)
   sAMOUNT72 = Format_Number(Trim$(txtAMOUNT72.Text), 2, False)
   sAMOUNT73 = Format_Number(Trim$(txtAMOUNT73.Text), 2, False)
   sAMOUNT74 = Format_Number(Trim$(txtAMOUNT74.Text), 2, False)
   '03/12/04

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_ID", sF128_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F1281_NO", sF1281_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F1281_DATE", sF1281_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EXPIRE_DATE", sEXPIRE_DATE) Then GoTo BEFORE_EXIT
   If sBUDGET_YEAR <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   End If
   
   '28/07/04
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE", sPart_type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MOF_DOC_NO", sMOF_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MOF_DOC_DATE", sMOF_DOC_DATE) Then GoTo BEFORE_EXIT
   '28/07/04
   
   If Not SASDAddVar(gSASc, pSASD, "DESC1", sDESC1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE1", sCODE1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC2", sDESC2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE2", sCODE2) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC3", sDESC3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE3", sCODE3) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC4", sDESC4) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE4", sCODE4) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC5", sDESC5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE5", sCODE5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC6", sDESC6) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE6", sCODE6) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC7", sDESC7) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE7", sCODE7) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC8", sDESC8) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC9", sDESC9) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE9", sCODE9) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC10", sDESC10) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_SEQ", sAPPR_SEQ) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "APPR_DATE", sAPPR_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME ", sUSER_NAME) Then GoTo BEFORE_EXIT
   
   '03/12/04
   If Not SASDAddVar(gSASc, pSASD, "DESC62", sDESC62) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC72", sDESC72) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC73", sDESC73) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DESC74", sDESC74) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "CODE62", sCODE62) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE72", sCODE72) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE73", sCODE73) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CODE74", sCODE74) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT5", sAMOUNT5) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT6", sAMOUNT6) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT62", sAMOUNT62) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT7", sAMOUNT7) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT72", sAMOUNT72) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT73", sAMOUNT73) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT74", sAMOUNT74) Then GoTo BEFORE_EXIT
   
   '03/12/04

   sFineStatus = "Y"
   sDebitStatus = "Y"
   sNewFlag = "Y"



   If Not SASDAddVar(gSASc, pSASD, "FINE_STATUS", sFineStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DEBIT_STATUS", sDebitStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "NEW_FLAG", sNewFlag) Then GoTo BEFORE_EXIT
 
   sPlanName = Trim$(txtPlanName.Text)
   If Not SASDAddVar(gSASc, pSASD, "PLAN_NAME", sPlanName) Then GoTo BEFORE_EXIT

   
   sPlanCode = Trim$(txtPlanCode.Text)
   If Not SASDAddVar(gSASc, pSASD, "PLAN_CODE", sPlanCode) Then GoTo BEFORE_EXIT
   
   
   sFundCode = Trim$(txtFundCode.Text)
   If Not SASDAddVar(gSASc, pSASD, "FUND_CODE", sFundCode) Then GoTo BEFORE_EXIT
   
   
   sMoneyCode = Trim$(txtMoneyCode.Text)
   If Not SASDAddVar(gSASc, pSASD, "MONEY_CODE", sMoneyCode) Then GoTo BEFORE_EXIT
   
   
   sActName = Trim$(txtActName.Text)
   If Not SASDAddVar(gSASc, pSASD, "ACT_NAME", sActName) Then GoTo BEFORE_EXIT

   
   sActCode = Trim$(txtActCode.Text)
   If Not SASDAddVar(gSASc, pSASD, "ACT_CODE", sActCode) Then GoTo BEFORE_EXIT
   
   
   sBudgetName = Trim$(txtBudgetName.Text)
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_NAME", sBudgetName) Then GoTo BEFORE_EXIT
  
   
   sBudgetCode = Trim$(txtBudgetCode.Text)
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_CODE", sBudgetCode) Then GoTo BEFORE_EXIT
   
   
   sFundReserveNo = Trim$(txtFundReserveNo.Text)
   If Not SASDAddVar(gSASc, pSASD, "RESERVE_NO", sFundReserveNo) Then GoTo BEFORE_EXIT

   
   sGfNO = Trim$(txtGfNo.Text)
   If Not SASDAddVar(gSASc, pSASD, "GF_NO", sGfNO) Then GoTo BEFORE_EXIT
 
   
   sTotalAmount = Format_Number(Trim$(txtTotAmount.Text), 2, False)
   If Not SASDAddVar(gSASc, pSASD, "TOTAL_AMOUNT", sTotalAmount) Then GoTo BEFORE_EXIT

   sPoNo = Trim$(txtPoNo.Text)
   If Not SASDAddVar(gSASc, pSASD, "PO_NO", sPoNo) Then GoTo BEFORE_EXIT
  
   
   If mskGfDate.Text <> gConstMskDate Then
      sGfDate = DateDMY2YMD(Trim$(mskGfDate.Text))
   End If
   
   If sGfDate <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "GF_DATE", sGfDate) Then GoTo BEFORE_EXIT
   End If


   'CALL SERVICE E6_UpdF128_1
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_UpdF128_1", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E6_UpdF128_1" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_UpdF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   

   txtUPDATE_USER.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUPDATE_DATETIME.Text = ThaiDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   
   EditData = True
   
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sSERVICE_OPTION As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim sBudget_Type As String
Dim sOrg_ID As String
Dim sF1281_NO As String
Dim sDocCount As Long

   LoadData = False
   
   If mF1281_606.F1281_NO = "" Then
      sF1281_NO = Trim$(txtF1281_NO.Text)
   Else
      sF1281_NO = mF1281_606.F1281_NO
   End If
      
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sBudget_Type = gCurrBudgetEquipType
   sOrg_ID = gUser.Org_ID
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   
   If sF1281_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F1281_NO", sF1281_NO) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   
   If Not CallService(gSASc, "E6_GetF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   'Check data
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   'sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   'Rowcount = val(sData)

   'OUTPUT
      mImplementFlag = gSASc.SASDGetValue(rcode, "ACC_IMPLEMENT_FLAG")
      mF1281_606.F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
      mF1281_606.Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
      mF1281_606.Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE")
      mF1281_606.Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
      mF1281_606.BUDGET_TYPE = gSASc.SASDGetValue(rcode, "BUDGET_TYPE")
      mF1281_606.F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
      
      mF1281_606.F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
      txtF101_NO.Text = mF1281_606.F101_NO
      
      mF1281_606.F101_DATE = gSASc.SASDGetValue(rcode, "F101_DATE")
      
      If ChangeFormatDate(mF1281_606.F101_DATE) <> gConstMskDate Then
         mskF101_DATE_P5.Text = ThaiDate(ChangeFormatDate(mF1281_606.F101_DATE))
      Else
         mskF101_DATE_P5.Text = ChangeFormatDate(mF1281_606.F101_DATE)
      End If
            
      mF1281_606.Req_Type = gSASc.SASDGetValue(rcode, "REQ_TYPE")
      txtREQ_TYPE.Text = Get_Return_Value_Name("REQ_TYPE", mF1281_606.Req_Type)
      
      mF1281_606.PROCURE_TYPE = gSASc.SASDGetValue(rcode, "PROCURE_TYPE")
      
      mF1281_606.PROCURE_METHOD = gSASc.SASDGetValue(rcode, "PROCURE_METHOD")
      mF1281_606.PROCURE_METHOD_DESC = gSASc.SASDGetValue(rcode, "PROCURE_METHOD_DESC")

      txtPROCURE_METHOD.Text = mF1281_606.PROCURE_METHOD_DESC
          
      mF1281_606.PART_TYPE = gSASc.SASDGetValue(rcode, "PART_TYPE")
      txtPART_TYPE.Text = mF1281_606.PART_TYPE
      
      mF1281_606.COMMITTEE1_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE1_NAME")
      txtCOMMITTEE1_NAME.Text = mF1281_606.COMMITTEE1_NAME
      
      mF1281_606.COMMITTEE1_POS = gSASc.SASDGetValue(rcode, "COMMITTEE1_POS")
      txtCOMMITTEE1_POS.Text = mF1281_606.COMMITTEE1_POS
      
      mF1281_606.COMMITTEE1_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE1_RES"))
      txtCOMMITTEE1_RES.Text = mF1281_606.COMMITTEE1_RES
      
      mF1281_606.COMMITTEE2_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE2_NAME")
      txtCOMMITTEE2_NAME.Text = mF1281_606.COMMITTEE2_NAME
      
      mF1281_606.COMMITTEE2_POS = gSASc.SASDGetValue(rcode, "COMMITTEE2_POS")
      txtCOMMITTEE2_POS.Text = mF1281_606.COMMITTEE2_POS
      
      mF1281_606.COMMITTEE2_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE2_RES"))
      txtCOMMITTEE2_RES.Text = mF1281_606.COMMITTEE2_RES
      
      mF1281_606.COMMITTEE3_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE3_NAME")
      txtCOMMITTEE3_NAME.Text = mF1281_606.COMMITTEE3_NAME
      
      mF1281_606.COMMITTEE3_POS = gSASc.SASDGetValue(rcode, "COMMITTEE3_POS")
      txtCOMMITTEE3_POS.Text = mF1281_606.COMMITTEE3_POS
      
      mF1281_606.COMMITTEE3_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE3_RES"))
      txtCOMMITTEE3_RES.Text = mF1281_606.COMMITTEE3_RES
      
      mF1281_606.f128_no = gSASc.SASDGetValue(rcode, "F128_NO")
      txtF128_NO.Text = mF1281_606.f128_no
      
      mF1281_606.f128_date = gSASc.SASDGetValue(rcode, "F128_DATE")
            
      If ChangeFormatDate(mF1281_606.f128_date) <> gConstMskDate Then
         mskF128_DATE_P4.Text = ThaiDate(ChangeFormatDate(mF1281_606.f128_date))
      Else
         mskF128_DATE_P4.Text = ChangeFormatDate(mF1281_606.f128_date)
      End If
            
      mF1281_606.CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
      txtCONSIGN_LOC.Text = mF1281_606.CONSIGN_LOC
      
      
            
      '#################### OPTION #######################
      sDocCount = val(SASDGetValue(gSASc, rcode, "DOC_COUNT"))
      
      mF1281_606.F020_id = ""
      mF1281_606.F020_NO = ""
      mF1281_606.F020_DATE = ""
      For i = 0 To sDocCount - 1
         If Len(mF1281_606.F020_id) <> 0 Then mF1281_606.F020_id = mF1281_606.F020_id & ", "
         mF1281_606.F020_id = mF1281_606.F020_id & SASDGetValue_Array(gSASc, rcode, "F020_ID", i)
         
         If Len(mF1281_606.F020_NO) <> 0 Then mF1281_606.F020_NO = mF1281_606.F020_NO & ", "
         mF1281_606.F020_NO = mF1281_606.F020_NO & SASDGetValue_Array(gSASc, rcode, "F020_NO", i)
         
         If Len(mF1281_606.F020_DATE) <> 0 Then mF1281_606.F020_DATE = mF1281_606.F020_DATE & ", "
         mF1281_606.F020_DATE = mF1281_606.F020_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "F020_DATE", i))
      Next i
      
      If Len(mF1281_606.F020_id) <> 0 Then
         txtNO.Text = mF1281_606.F020_NO
         txtFORM_TYPE.Text = "ใบขอเบิกข้ามศูนย์เครื่องจักรกล"
      End If
      
      If Len(mF1281_606.F020_DATE) <> 0 Then
         mskDATE_P6.Text = mF1281_606.F020_DATE
      End If
      
      If Len(mF1281_606.F020_id) = 0 Then
         mF1281_606.PART_REQ_ID = ""
         mF1281_606.DOC_NO = ""
         mF1281_606.DOC_DATE = ""
         For i = 0 To sDocCount - 1
            If Len(mF1281_606.PART_REQ_ID) <> 0 Then mF1281_606.PART_REQ_ID = mF1281_606.PART_REQ_ID & ", "
            mF1281_606.PART_REQ_ID = mF1281_606.PART_REQ_ID & SASDGetValue_Array(gSASc, rcode, "PART_REQ_ID", i)
            
            If Len(mF1281_606.DOC_NO) <> 0 Then mF1281_606.DOC_NO = mF1281_606.DOC_NO & ", "
            mF1281_606.DOC_NO = mF1281_606.DOC_NO & SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
            
            If Len(mF1281_606.DOC_DATE) <> 0 Then mF1281_606.DOC_DATE = mF1281_606.DOC_DATE & ", "
            mF1281_606.DOC_DATE = mF1281_606.DOC_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "DOC_DATE", i))
         Next i
         
         If Len(mF1281_606.PART_REQ_ID) <> 0 Then
            txtFORM_TYPE.Text = "ใบเบิก"
            txtNO.Text = mF1281_606.DOC_NO
         End If
         
         If Len(mF1281_606.DOC_DATE) <> 0 Then
            mskDATE_P6.Text = mF1281_606.DOC_DATE
         End If
      End If
      
      If Len(mF1281_606.PART_REQ_ID) = 0 Then
         mF1281_606.SERVICE_PRIVATE_ID = ""
         mF1281_606.DOC_NO = ""
         mF1281_606.START_DATE = ""
         For i = 0 To sDocCount - 1
            If Len(mF1281_606.SERVICE_PRIVATE_ID) <> 0 Then mF1281_606.SERVICE_PRIVATE_ID = mF1281_606.SERVICE_PRIVATE_ID & ", "
            mF1281_606.SERVICE_PRIVATE_ID = mF1281_606.SERVICE_PRIVATE_ID & SASDGetValue_Array(gSASc, rcode, "SERVICE_PRIVATE_ID", i)
            
            If Len(mF1281_606.DOC_NO) <> 0 Then mF1281_606.DOC_NO = mF1281_606.DOC_NO & ", "
            mF1281_606.DOC_NO = mF1281_606.DOC_NO & SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
            
            If Len(mF1281_606.START_DATE) <> 0 Then mF1281_606.START_DATE = mF1281_606.START_DATE & ", "
            mF1281_606.START_DATE = mF1281_606.START_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "START_DATE", i))
         Next i
      
         If Len(mF1281_606.SERVICE_PRIVATE_ID) <> 0 Then
            txtFORM_TYPE.Text = "ใบบันทึกงานซ่อม"
            txtNO.Text = mF1281_606.DOC_NO
         End If
         
         If Len(mF1281_606.START_DATE) <> 0 Then
            mskDATE_P6.Text = mF1281_606.START_DATE
         End If
      End If
      
      '28/07/04
      mF1281_606.MOF_DOC_NO = gSASc.SASDGetValue(rcode, "MOF_DOC_NO")
      txtMOF_DOC_NO.Text = mF1281_606.MOF_DOC_NO
      
      mF1281_606.MOF_DOC_DATE = gSASc.SASDGetValue(rcode, "MOF_DOC_DATE")
      If mF1281_606.MOF_DOC_DATE <> "" Then
         mF1281_606.MOF_DOC_DATE = ThaiDate(ChangeFormatDate(mF1281_606.MOF_DOC_DATE))
         mskMOF_DOC_DATE.Text = mF1281_606.MOF_DOC_DATE
      End If
      '28/07/04
      
      '################### END OPTION ######################
      
      mF1281_606.F1281_NO = gSASc.SASDGetValue(rcode, "F1281_NO")
      txtF1281_NO.Text = mF1281_606.F1281_NO
      
      mF1281_606.F1281_DATE_P3 = gSASc.SASDGetValue(rcode, "F1281_DATE")
            
      If ChangeFormatDate(mF1281_606.F1281_DATE_P3) <> gConstMskDate Then
         mskF1281_DATE_P3.Text = ThaiDate(ChangeFormatDate(mF1281_606.F1281_DATE_P3))
      Else
         mskF1281_DATE_P3.Text = ChangeFormatDate(mF1281_606.F1281_DATE_P3)
      End If
      
      
      mF1281_606.EXPIRE_DATE_P2 = gSASc.SASDGetValue(rcode, "EXPIRE_DATE")
            
      If ChangeFormatDate(mF1281_606.EXPIRE_DATE_P2) <> gConstMskDate Then
         mskEXPIRE_DATE_P2.Text = ThaiDate(ChangeFormatDate(mF1281_606.EXPIRE_DATE_P2))
      Else
         mskEXPIRE_DATE_P2.Text = ChangeFormatDate(mF1281_606.EXPIRE_DATE_P2)
      End If
      
      mF1281_606.CONSIGNEE_NAME = gSASc.SASDGetValue(rcode, "CONSIGNEE_NAME")
      txtCONSIGNEE_NAME.Text = mF1281_606.CONSIGNEE_NAME
            
      mF1281_606.CONSIGNEE_POS = gSASc.SASDGetValue(rcode, "CONSIGNEE_POS")
      txtCONSIGNEE_POS.Text = mF1281_606.CONSIGNEE_POS
      
      mF1281_606.CONSIGNEE_DATE = gSASc.SASDGetValue(rcode, "CONSIGNEE_DATE")
      'mskCONSIGNEE_DATE_P1.Text = ThaiDate(ChangeFormatDate(mF1281_606.CONSIGNEE_DATE))
      
      If ChangeFormatDate(mF1281_606.CONSIGNEE_DATE) <> gConstMskDate Then
         mskCONSIGNEE_DATE_P1.Text = ThaiDate(ChangeFormatDate(mF1281_606.CONSIGNEE_DATE))
      Else
         mskCONSIGNEE_DATE_P1.Text = ChangeFormatDate(mF1281_606.CONSIGNEE_DATE)
      End If
      
      
         
'      mF1281_606.NEW_FLAG = gSASc.SASDGetValue(rcode, "NEW_FLAG")
'      txt.Text = mF1281_606.NEW_FLAG
      
      mF1281_606.PLAN_CODE = gSASc.SASDGetValue(rcode, "PLAN_CODE")
      txtPlanCode.Text = mF1281_606.PLAN_CODE
      
      mF1281_606.PLAN_NAME = gSASc.SASDGetValue(rcode, "PLAN_NAME")
      txtPlanName.Text = mF1281_606.PLAN_NAME
      
      mF1281_606.FUND_CODE = gSASc.SASDGetValue(rcode, "FUND_CODE")
      txtFundCode.Text = mF1281_606.FUND_CODE
      
      mF1281_606.MONEY_CODE = gSASc.SASDGetValue(rcode, "MONEY_CODE")
      txtMoneyCode.Text = mF1281_606.MONEY_CODE
      
      mF1281_606.ACT_CODE = gSASc.SASDGetValue(rcode, "ACT_CODE")
      txtActCode.Text = mF1281_606.ACT_CODE
      
      mF1281_606.ACT_NAME = gSASc.SASDGetValue(rcode, "ACT_NAME")
      txtActName.Text = mF1281_606.ACT_NAME
      
      mF1281_606.BUDGET_CODE = gSASc.SASDGetValue(rcode, "BUDGET_CODE")
      txtBudgetCode.Text = mF1281_606.BUDGET_CODE
      
      mF1281_606.BUDGET_NAME = gSASc.SASDGetValue(rcode, "BUDGET_NAME")
      txtBudgetName.Text = mF1281_606.BUDGET_NAME
      
      mF1281_606.FUND_RESERVE_NO = gSASc.SASDGetValue(rcode, "FUND_RESERVE_NO")
      txtFundReserveNo.Text = mF1281_606.FUND_RESERVE_NO
      
      mF1281_606.amount = gSASc.SASDGetValue(rcode, "AMOUNT")
      txtTotAmount.Text = mF1281_606.amount
      
      mF1281_606.GF_NO = gSASc.SASDGetValue(rcode, "GF_NO")
      txtGfNo.Text = mF1281_606.GF_NO
      
      mF1281_606.NEW_FLAG = gSASc.SASDGetValue(rcode, "NEW_FLAG")
     ' txtGfNo.Text = mF1281_606.GF_NO
      
      
      mF1281_606.GF_DATE = gSASc.SASDGetValue(rcode, "GF_DATE")
      If ChangeFormatDate(mF1281_606.GF_DATE) <> gConstMskDate Then
         mskGfDate.Text = ThaiDate(ChangeFormatDate(mF1281_606.GF_DATE))
      Else
         mskGfDate.Text = ChangeFormatDate(mF1281_606.GF_DATE)
      End If

      
      mF1281_606.PO_NO = gSASc.SASDGetValue(rcode, "PO_NO")
      txtPoNo.Text = mF1281_606.PO_NO
      
'      mF1281_606.FINE_STATUS = gSASc.SASDGetValue(rcode, "FINE_STATUS")
'      txtFin.Text = mF1281_606.FINE_STATUS
'
'      mF1281_606.DEBIT_STATUS = gSASc.SASDGetValue(rcode, "DEBIT_STATUS")
'      txt.Text = mF1281_606.DEBIT_STATUS
      
      
      mF1281_606.BUDGET_YEAR = gSASc.SASDGetValue(rcode, "BUDGET_YEAR")
      txtBUDGET_YEAR.Text = mF1281_606.BUDGET_YEAR
      txtBUDGET_YEAR_.Text = mF1281_606.BUDGET_YEAR
      
      mF1281_606.DESC1 = gSASc.SASDGetValue(rcode, "DESC_1")
      txtDESC1.Text = mF1281_606.DESC1
      
      mF1281_606.CODE1 = gSASc.SASDGetValue(rcode, "CODE_1")
      txtCODE1.Text = mF1281_606.CODE1
      
      mF1281_606.DESC2 = gSASc.SASDGetValue(rcode, "DESC_2")
      txtDESC2.Text = mF1281_606.DESC2
      
      mF1281_606.CODE2 = gSASc.SASDGetValue(rcode, "CODE_2")
      txtCODE2.Text = mF1281_606.CODE2
      
      mF1281_606.DESC3 = gSASc.SASDGetValue(rcode, "DESC_3")
      txtDESC3.Text = mF1281_606.DESC3
      
      mF1281_606.CODE3 = gSASc.SASDGetValue(rcode, "CODE_3")
      txtCODE3.Text = mF1281_606.CODE3
      
      mF1281_606.DESC4 = gSASc.SASDGetValue(rcode, "DESC_4")
      txtDESC4.Text = mF1281_606.DESC4
      
      mF1281_606.CODE4 = gSASc.SASDGetValue(rcode, "CODE_4")
      txtCODE4.Text = mF1281_606.CODE4
      
      mF1281_606.DESC5 = gSASc.SASDGetValue(rcode, "DESC_5")
      txtDESC5.Text = mF1281_606.DESC5
      
      mF1281_606.CODE5 = gSASc.SASDGetValue(rcode, "CODE_5")
      txtCODE5.Text = mF1281_606.CODE5
      
      mF1281_606.DESC6 = gSASc.SASDGetValue(rcode, "DESC_6")
      txtDESC6.Text = mF1281_606.DESC6
      
      mF1281_606.CODE6 = gSASc.SASDGetValue(rcode, "CODE_6")
      txtCODE6.Text = mF1281_606.CODE6
      
      mF1281_606.DESC7 = gSASc.SASDGetValue(rcode, "DESC_7")
      txtDESC7.Text = mF1281_606.DESC7
      
      mF1281_606.CODE7 = gSASc.SASDGetValue(rcode, "CODE_7")
      txtCODE7.Text = mF1281_606.CODE7
      
      mF1281_606.DESC8 = gSASc.SASDGetValue(rcode, "DESC_8")
      If CDbl_EX(mF1281_606.DESC8) > 0 Then
         txtDESC8.Text = Format_Number(Trim$(mF1281_606.DESC8), 2, True)
      End If
      
      mF1281_606.DESC9 = gSASc.SASDGetValue(rcode, "DESC_9")
      txtDESC9.Text = mF1281_606.DESC9
      
      mF1281_606.CODE9 = gSASc.SASDGetValue(rcode, "CODE_9")
      txtCODE9.Text = mF1281_606.CODE9
      
      mF1281_606.DESC10 = gSASc.SASDGetValue(rcode, "DESC_10")
      txtDESC10.Text = mF1281_606.DESC10
            
      mF1281_606.APPR_SEQ = gSASc.SASDGetValue(rcode, "APPR_SEQ")
      txtAPPR_SEQ.Text = mF1281_606.APPR_SEQ
      
      mF1281_606.APPR_DATE = gSASc.SASDGetValue(rcode, "APPR_DATE")
            
      If ChangeFormatDate(mF1281_606.APPR_DATE) <> gConstMskDate Then
         mskAPPR_DATE_P2.Text = ThaiDate(ChangeFormatDate(mF1281_606.APPR_DATE))
      Else
         mskAPPR_DATE_P2.Text = ChangeFormatDate(mF1281_606.APPR_DATE)
      End If
      
      mF1281_606.DOC_STATUS = gSASc.SASDGetValue(rcode, "DOC_STATUS")
      
      mF1281_606.CREATE_USER = gSASc.SASDGetValue(rcode, "CREATE_USER")
      txtCREATE_USER.Text = mF1281_606.CREATE_USER
      
      mF1281_606.CREATE_DATETIME = gSASc.SASDGetValue(rcode, "CREATE_DATETIME")
      txtCREATE_DATETIME.Text = ThaiDate(mF1281_606.CREATE_DATETIME)
      
      mF1281_606.UPDATE_USER = gSASc.SASDGetValue(rcode, "UPDATE_USER")
      txtUPDATE_USER.Text = mF1281_606.UPDATE_USER
      
      mF1281_606.UPDATE_DATETIME = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")
      txtUPDATE_DATETIME.Text = ThaiDate(mF1281_606.UPDATE_DATETIME)
      
      mF1281_606.CONSIGNEE_REMARK = gSASc.SASDGetValue(rcode, "REMARK")
      txtREMARK.Text = mF1281_606.CONSIGNEE_REMARK
      
      '########################## 02/12/2547
      mF1281_606.AMOUNT5 = gSASc.SASDGetValue(rcode, "AMOUNT_5")
      If CDbl_EX(mF1281_606.AMOUNT5) > 0 Then
         txtAMOUNT5.Text = Format_Number(Trim$(mF1281_606.AMOUNT5), 2, True)
      End If
      mF1281_606.AMOUNT6 = gSASc.SASDGetValue(rcode, "AMOUNT_6")
      If CDbl_EX(mF1281_606.AMOUNT6) > 0 Then
         txtAMOUNT6.Text = Format_Number(Trim$(mF1281_606.AMOUNT6), 2, True)
      End If
      mF1281_606.AMOUNT62 = gSASc.SASDGetValue(rcode, "AMOUNT_62")
      If CDbl_EX(mF1281_606.AMOUNT62) > 0 Then
         txtAMOUNT62.Text = Format_Number(Trim$(mF1281_606.AMOUNT62), 2, True)
      End If
      mF1281_606.AMOUNT7 = gSASc.SASDGetValue(rcode, "AMOUNT_7")
      If CDbl_EX(mF1281_606.AMOUNT7) > 0 Then
         txtAMOUNT7.Text = Format_Number(Trim$(mF1281_606.AMOUNT7), 2, True)
      End If
      mF1281_606.AMOUNT72 = gSASc.SASDGetValue(rcode, "AMOUNT_72")
      If CDbl_EX(mF1281_606.AMOUNT72) > 0 Then
         txtAMOUNT72.Text = Format_Number(Trim$(mF1281_606.AMOUNT72), 2, True)
      End If
      mF1281_606.AMOUNT73 = gSASc.SASDGetValue(rcode, "AMOUNT_73")
      If CDbl_EX(mF1281_606.AMOUNT73) > 0 Then
         txtAMOUNT73.Text = Format_Number(Trim$(mF1281_606.AMOUNT73), 2, True)
      End If
      mF1281_606.AMOUNT74 = gSASc.SASDGetValue(rcode, "AMOUNT_74")
      If CDbl_EX(mF1281_606.AMOUNT74) > 0 Then
         txtAMOUNT74.Text = Format_Number(Trim$(mF1281_606.AMOUNT74), 2, True)
      End If
      
      mF1281_606.DESC62 = gSASc.SASDGetValue(rcode, "DESC_62")
      txtDESC62.Text = mF1281_606.DESC62
      mF1281_606.DESC72 = gSASc.SASDGetValue(rcode, "DESC_72")
      txtDESC72.Text = mF1281_606.DESC72
      mF1281_606.DESC73 = gSASc.SASDGetValue(rcode, "DESC_73")
      txtDESC73.Text = mF1281_606.DESC73
      mF1281_606.DESC74 = gSASc.SASDGetValue(rcode, "DESC_74")
      txtDESC74.Text = mF1281_606.DESC74
      
      mF1281_606.CODE62 = gSASc.SASDGetValue(rcode, "CODE_62")
      txtCODE62.Text = mF1281_606.CODE62
      mF1281_606.CODE72 = gSASc.SASDGetValue(rcode, "CODE_72")
      txtCODE72.Text = mF1281_606.CODE72
      mF1281_606.CODE73 = gSASc.SASDGetValue(rcode, "CODE_73")
      txtCODE73.Text = mF1281_606.CODE73
      mF1281_606.CODE74 = gSASc.SASDGetValue(rcode, "CODE_74")
      txtCODE74.Text = mF1281_606.CODE74
      
      '########################## 02/12/2547
      
      mF1281_606.FINE_FLAG = gSASc.SASDGetValue(rcode, "FINE_FLAG")
      mF1281_606.FINE_AMOUNT = gSASc.SASDGetValue(rcode, "FINE_AMOUNT")
      mF1281_606.FINE_REMARK = gSASc.SASDGetValue(rcode, "FINE_REMARK")
      If mF1281_606.FINE_FLAG = "Y" Then
         txtFINE_AMOUNT.Text = Format_Number(mF1281_606.FINE_AMOUNT, 2, True)
         txtFINE_REMARK.Text = mF1281_606.FINE_REMARK
         fraFine.Visible = True
      Else
         txtFINE_AMOUNT.Text = ""
         txtFINE_REMARK.Text = ""
         fraFine.Visible = False
      End If

      
   LoadData = True

   lost_focus_f1281_no = Trim$(txtF1281_NO.Text)
   Call SmartTab1.Click_Tab(0)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function CDbl_EX(strTEMP As String) As Double
On Error GoTo ErrHandle
   
   If Trim$(strTEMP) = "" Then
      CDbl_EX = "0.00"
      GoTo BEFORE_EXIT
   End If
   
   CDbl_EX = CDbl(strTEMP)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CDbl_EX")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function Validate_Sequence_Date() As Boolean
On Error GoTo ErrHandle
Dim strMid As String
Dim str1 As String
Dim str2_1 As String
Dim str2_2 As String
Dim str3 As String
Dim str4 As String
Dim str5 As String
Dim str6 As String

strMid = "ต้องมากกว่า"
str1 = "วันที่ตรวจรับ"
str2_1 = "วันสิ้นสุดการส่งมอบ"
str2_2 = "วันที่อนุมัติ"
str3 = "วันที่จัดทำใบตรวจรับ"
str4 = "วันที่ ใบสั่งซื้อ / สั่งจ้าง"
str5 = "วันที่ใบขอซื้อ / จ้าง"
str6 = "วันที่จัดทำใบเบิก"

Validate_Sequence_Date = False
   
  If DateCompare(mskEXPIRE_DATE_P2.Text, mskF1281_DATE_P3.Text) > 0 Then
     Call MsgBox(str2_1 & strMid & str3, vbExclamation, MSG_TITLE_EXCLAMATION)
     GoTo BEFORE_EXIT
  End If
  
 If DateCompare(mskF128_DATE_P4.Text, mskF1281_DATE_P3.Text) < 0 Then
     Call MsgBox(str1 & strMid & str4, vbExclamation, MSG_TITLE_EXCLAMATION)
     GoTo BEFORE_EXIT
 End If


Validate_Sequence_Date = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Sequence_Date")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
      

   
   If Trim$(txtF1281_NO.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF1281_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If Not Validate_Date(mskF1281_DATE_P3.Text, True, , "ลงวันที่") Then
      mLock.UnlockUI
      mskF1281_DATE_P3.Enabled = True
      mskF1281_DATE_P3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskEXPIRE_DATE_P2.Text, True, , Label7.Caption, , False) Then
      mLock.UnlockUI
      mskEXPIRE_DATE_P2.Enabled = True
      mskEXPIRE_DATE_P2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskAPPR_DATE_P2.Text, , , "ลงวันที่(สำหรับเจ้าหน้าที่)", , False) Then
      mLock.UnlockUI
      mskAPPR_DATE_P2.Enabled = True
      mskAPPR_DATE_P2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskMOF_DOC_DATE.Text) <> gConstMskDate Then
      If Not Validate_Date(mskMOF_DOC_DATE.Text, True, , "วันที่ฎีกา", True, False) Then
         mLock.UnlockUI
         mskMOF_DOC_DATE.Enabled = True
         mskMOF_DOC_DATE.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtMOF_DOC_NO.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, Label45.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtMOF_DOC_NO.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtMOF_DOC_NO.Text) <> "" Then
      If Trim$(mskMOF_DOC_DATE.Text = gConstMskDate) Then
         Call MsgBox(GetMsg(Missing_Data, "วันที่ฎีกา"), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskMOF_DOC_DATE.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Date(mskMOF_DOC_DATE.Text, True, , "วันที่ฎีกา", True, False) Then
         mLock.UnlockUI
         mskMOF_DOC_DATE.Enabled = True
         mskMOF_DOC_DATE.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   If Not txtActCode.Locked Then
      If Len(txtActCode.Text) > MAX_ACT_CODE Then
         Call MsgBox("ข้อมูลรหัสกิจกรรมหลักไม่ถูกต้อง [ต้องไม่เกิน" & MAX_ACT_CODE & "ตัวอักษร] โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         SmartTab1.Selected(1) = True
         txtActCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS606 = Nothing
   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub mskAPPR_DATE_P2_GotFocus()
On Error GoTo ErrHandle
   If Trim$(mskAPPR_DATE_P2.Text) <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskAPPR_DATE_P2)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskAPPR_DATE_P2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskEXPIRE_DATE_P2_GotFocus()
On Error GoTo ErrHandle
   If Trim$(mskEXPIRE_DATE_P2.Text) <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskEXPIRE_DATE_P2)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskEXPIRE_DATE_P2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub mskF1281_DATE_P3_GotFocus()
On Error GoTo ErrHandle
   If Trim$(mskF1281_DATE_P3.Text) <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskF1281_DATE_P3)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskF1281_DATE_P3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(Index As Integer)
On Error GoTo ErrHandle
  
   If Index = 0 Then
      Frame6.Visible = False
      Frame4.Visible = False
      Frame5.Visible = True
   ElseIf Index = 1 Then
         
      If mF1281_606.NEW_FLAG = "Y" Or mF1281_606.NEW_FLAG = "" Then
         Frame4.Visible = False
         Frame6.Visible = True
      Else
         Frame4.Visible = True
         Frame6.Visible = False
      End If
      
      Frame5.Visible = False
      
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtAMOUNT5_GotFocus()
On Error GoTo ErrHandle
   If txtAMOUNT5.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAMOUNT5)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT5_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtAMOUNT5_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtAMOUNT6_GotFocus()
On Error GoTo ErrHandle
   If txtAMOUNT6.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAMOUNT6)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT6_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtAMOUNT6_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtAMOUNT62_GotFocus()
On Error GoTo ErrHandle
   If txtAMOUNT62.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAMOUNT62)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT62_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtAMOUNT62_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtAMOUNT7_GotFocus()
On Error GoTo ErrHandle
   If txtAMOUNT7.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAMOUNT7)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT7_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtAMOUNT7_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtAMOUNT72_GotFocus()
On Error GoTo ErrHandle
   If txtAMOUNT72.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAMOUNT72)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT72_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtAMOUNT72_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtAMOUNT73_GotFocus()
On Error GoTo ErrHandle
   If txtAMOUNT73.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAMOUNT73)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT73_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtAMOUNT73_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtAMOUNT74_GotFocus()
On Error GoTo ErrHandle
   If txtAMOUNT74.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAMOUNT74)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT74_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtAMOUNT74_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDESC62_GotFocus()
On Error GoTo ErrHandle
   If txtDESC62.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC62)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtDESC62_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtDESC62_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDESC72_GotFocus()
On Error GoTo ErrHandle
   If txtDESC72.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC72)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtDESC72_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtDESC72_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDESC73_GotFocus()
On Error GoTo ErrHandle
   If txtDESC73.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC73)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtDESC73_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtDESC73_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDESC74_GotFocus()
On Error GoTo ErrHandle
   If txtDESC74.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC74)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtDESC74_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtDESC74_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCODE62_GotFocus()
On Error GoTo ErrHandle
   If txtCODE62.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE62)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtCODE62_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtCODE62_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCODE72_GotFocus()
On Error GoTo ErrHandle
   If txtCODE72.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE72)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtCODE72_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtCODE72_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCODE73_GotFocus()
On Error GoTo ErrHandle
   If txtCODE73.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE73)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtCODE73_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtCODE73_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCODE74_GotFocus()
On Error GoTo ErrHandle
   If txtCODE74.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE74)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtCODE74_GotFocus")
    Err.Raise gErrhandler.LastErrNo, "txtCODE74_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtAMOUNT5_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtAMOUNT5.Text) = "" Then GoTo BEFORE_EXIT

   If Not IsNumeric(txtAMOUNT5.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT5.Enabled = True
      txtAMOUNT5.SetFocus
      GoTo BEFORE_EXIT
   End If

   strTEMP = Trim$(txtAMOUNT5.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT5.Enabled = True
      txtAMOUNT5.SetFocus
      GoTo BEFORE_EXIT
   End If

   txtAMOUNT5.Text = Format_Number(Trim$(txtAMOUNT5.Text), 2, True)
   

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT5_LostFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub txtAMOUNT6_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtAMOUNT6.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtAMOUNT6.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT6.Enabled = True
      txtAMOUNT6.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtAMOUNT6.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT6.Enabled = True
      txtAMOUNT6.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   txtAMOUNT6.Text = Format_Number(Trim$(txtAMOUNT6.Text), 2, True)
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT6_LostFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub txtAMOUNT62_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtAMOUNT62.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtAMOUNT62.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT62.Enabled = True
      txtAMOUNT62.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtAMOUNT62.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT62.Enabled = True
      txtAMOUNT62.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   txtAMOUNT62.Text = Format_Number(Trim$(txtAMOUNT62.Text), 2, True)
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT62_LostFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub txtAMOUNT7_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtAMOUNT7.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtAMOUNT7.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT7.Enabled = True
      txtAMOUNT7.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtAMOUNT7.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT7.Enabled = True
      txtAMOUNT7.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   txtAMOUNT7.Text = Format_Number(Trim$(txtAMOUNT7.Text), 2, True)
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT7_LostFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub txtAMOUNT72_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtAMOUNT72.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtAMOUNT72.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT72.Enabled = True
      txtAMOUNT72.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtAMOUNT72.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT72.Enabled = True
      txtAMOUNT72.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   txtAMOUNT72.Text = Format_Number(Trim$(txtAMOUNT72.Text), 2, True)

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT72_LostFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub txtAMOUNT73_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtAMOUNT73.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtAMOUNT73.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT73.Enabled = True
      txtAMOUNT73.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtAMOUNT73.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT73.Enabled = True
      txtAMOUNT73.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   txtAMOUNT73.Text = Format_Number(Trim$(txtAMOUNT73.Text), 2, True)

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT73_LostFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub txtAMOUNT74_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtAMOUNT74.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtAMOUNT74.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT74.Enabled = True
      txtAMOUNT74.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtAMOUNT74.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 12 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAMOUNT74.Enabled = True
      txtAMOUNT74.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   txtAMOUNT74.Text = Format_Number(Trim$(txtAMOUNT74.Text), 2, True)


BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "txtAMOUNT74_LostFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub txtAPPR_SEQ_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtAPPR_SEQ.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtAPPR_SEQ)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAPPR_SEQ_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBUDGET_YEAR_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtBUDGET_YEAR.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtBUDGET_YEAR)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBUDGET_YEAR_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub txtCODE1_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE1.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE1)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCODE2_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE2.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE2)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCODE3_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE3.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE3)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCODE4_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE4.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE4)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE4_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCODE5_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE5.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE5)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE5_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCODE6_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE6.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE6)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE6_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCODE7_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE7.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE7)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE7_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtCODE9_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtCODE9.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCODE9)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCODE9_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDESC1_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC1.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC1)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDESC10_LostFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC10.Text) <> "" Then
      mLock.UnlockUI
      txtDESC10.Text = Format_Number(Trim$(txtDESC10.Text), 0, True)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC10_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDESC2_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC2.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC2)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDESC3_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC3.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC3)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDESC4_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC4.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC4)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC4_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDESC5_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC5.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC5)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC5_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDESC6_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC6.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC6)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC6_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub txtDESC7_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC7.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC7)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC7_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDESC8_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC8.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC8)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC8_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDESC8_LostFocus()
On Error GoTo ErrHandle
Dim strTEMP As String

   
   If Trim$(txtDESC8.Text) = "" Then GoTo BEFORE_EXIT
   
   If Not IsNumeric(txtDESC8.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDESC8.Enabled = True
      txtDESC8.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   strTEMP = Trim$(txtDESC8.Text)
   strTEMP = Format_Number(strTEMP, 2, True)
   If Len(strTEMP) > 13 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงิน", " [ตัวเลขทศนิยม 8,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDESC8.Enabled = True
      txtDESC8.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   txtDESC8.Text = Format_Number(Trim$(txtDESC8.Text), 2, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC8_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDESC9_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC9.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC9)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC9_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDESC10_GotFocus()
On Error GoTo ErrHandle
   If Trim$(txtDESC10.Text) <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtDESC10)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDESC10_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_NO_Change()
On Error GoTo ErrHandle

   If ((iMode = Ready Or iMode = Initial) And Trim$(lost_focus_f1281_no) <> "") Then
         lost_focus_f1281_no = ""
         mOld_Doc_no = ""
         mImplementFlag = ""
         'Call ClearAll
         Call ClearAll_Except("txtF1281_NO")
         Call ClearOld
         Call Clear_mF1281_606
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
'         mLock.UnlockUI
'         txtF1281_NO.SetFocus
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_NO_GotFocus()
On Error GoTo ErrHandle
   If txtF1281_NO.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtF1281_NO)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_NO_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_NO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

      
      If KeyAscii = 13 And iMode <> edit And iMode <> Add Then
      
         If Not CheckKeyPress_Permission(cmdView.tag, KeyAscii) Then
            GoTo BEFORE_EXIT
         End If
      
         If Trim$(txtF1281_NO.Text) = "" Then
               iMode = Initial
               Call ClearField
               Call ClearAll
               Call ClearOld
               Call Clear_mF1281_606
               mLock.UnlockUI
               If txtF1281_NO.Enabled And txtF1281_NO.Visible Then
                  txtF1281_NO.SetFocus
               End If
               Call SetMode(Me, iMode)
               Call SetButton(iMode)
               GoTo BEFORE_EXIT
         Else
               If Trim$(mOld_Doc_no) <> Trim$(txtF1281_NO.Text) Then
                        If Not LoadData() Then
                           iMode = Initial
                           'Call ClearField
                           Call ClearAll_Except("txtF1281_NO")
                           Call ClearOld
                           Call Clear_mF1281_606
                           mLock.UnlockUI
                           If txtF1281_NO.Enabled And txtF1281_NO.Visible Then
                              txtF1281_NO.SetFocus
                           End If
                           Call SetMode(Me, iMode)
                           Call SetButton(iMode)
                           mOld_Doc_no = ""
                           mImplementFlag = ""
                           GoTo BEFORE_EXIT
                        Else
                           lost_focus_f1281_no = Trim$(txtF1281_NO.Text)
                           mOld_Doc_no = Trim$(txtF1281_NO.Text)
                           iMode = Ready
                           SmartTab1.Selected(0) = True
                           Call Refresh_Tab_Control(Me)
                           Call SetMode(Me, iMode)
                           Call SetButton(iMode)
                           'Call LoadData
                           'Call SelectData
                        End If
               End If
         End If
      End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_NO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If txtREMARK.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtREMARK)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtREMARK_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function LoadData_Committee() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sBudget_Type As String
Dim sOrg_ID As String
Dim sCode As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim strTEMP As String
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String


   LoadData_Committee = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sBudget_Type = gCurrBudgetEquipType
   sOrg_ID = gUser.Org_ID
   
   If mF1281_606.f128_no <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F128_NO", mF1281_606.f128_no) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   If sBudget_Type <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBudget_Type) Then GoTo BEFORE_EXIT
   End If
   
   If sOrg_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   End If
   

   If Not CallService(gSASc, "E6_GetCommittee", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA ' 1003
            gDetail = pMsg
            Call MsgBox(GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If

      '#################### OUTPUT ######################
   
      'mF1281_606.F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
      mF1281_606.Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
      mF1281_606.Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE")
      mF1281_606.Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
      mF1281_606.BUDGET_TYPE = gSASc.SASDGetValue(rcode, "BUDGET_TYPE")
      
      mF1281_606.F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
      
      mF1281_606.F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
      txtF101_NO.Text = mF1281_606.F101_NO
      
      mF1281_606.F101_DATE = gSASc.SASDGetValue(rcode, "F101_DATE")
      
      If ChangeFormatDate(mF1281_606.F101_DATE) <> gConstMskDate Then
         mskF101_DATE_P5.Text = BCDate(ChangeFormatDate(mF1281_606.F101_DATE))
      Else
         mskF101_DATE_P5.Text = ChangeFormatDate(mF1281_606.F101_DATE)
      End If
      
      mF1281_606.Req_Type = gSASc.SASDGetValue(rcode, "REQ_TYPE")
      txtREQ_TYPE.Text = Get_Return_Value_Name("REQ_TYPE", mF1281_606.Req_Type)
      
      mF1281_606.PROCURE_TYPE = gSASc.SASDGetValue(rcode, "PROCURE_TYPE")
      
      mF1281_606.PROCURE_METHOD = gSASc.SASDGetValue(rcode, "PROCURE_METHOD")
'      txtPROCURE_METHOD.Text = Get_Return_Value_Name("PROCURE_METHOD", mF1281_606.PROCURE_METHOD)
      
      mF1281_606.COMMITTEE1_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE1_NAME")
      txtCOMMITTEE1_NAME.Text = mF1281_606.COMMITTEE1_NAME
      
      mF1281_606.COMMITTEE1_POS = gSASc.SASDGetValue(rcode, "COMMITTEE1_POS")
      txtCOMMITTEE1_POS.Text = mF1281_606.COMMITTEE1_POS
      
      mF1281_606.COMMITTEE1_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE1_RES"))
      txtCOMMITTEE1_RES.Text = mF1281_606.COMMITTEE1_RES
      
      mF1281_606.COMMITTEE2_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE2_NAME")
      txtCOMMITTEE2_NAME.Text = mF1281_606.COMMITTEE2_NAME
      
      mF1281_606.COMMITTEE2_POS = gSASc.SASDGetValue(rcode, "COMMITTEE2_POS")
      txtCOMMITTEE2_POS.Text = mF1281_606.COMMITTEE2_POS
      
      mF1281_606.COMMITTEE2_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE2_RES"))
      txtCOMMITTEE2_RES.Text = mF1281_606.COMMITTEE2_RES
      
      mF1281_606.COMMITTEE3_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE3_NAME")
      txtCOMMITTEE3_NAME.Text = mF1281_606.COMMITTEE3_NAME
      
      mF1281_606.COMMITTEE3_POS = gSASc.SASDGetValue(rcode, "COMMITTEE3_POS")
      txtCOMMITTEE3_POS.Text = mF1281_606.COMMITTEE3_POS
      
      mF1281_606.COMMITTEE3_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE3_RES"))
      txtCOMMITTEE3_RES.Text = mF1281_606.COMMITTEE3_RES
      
'      mF1281_606.f128_no = gSASc.SASDGetValue(rcode, "F128_NO")
'      txtF128_NO.Text = mF1281_606.f128_no
      
'      mF1281_606.f128_date = gSASc.SASDGetValue(rcode, "F128_DATE")
            
'      If ChangeFormatDate(mF1281_606.f128_date) <> gConstMskDate Then
'         mskF128_DATE_P4.Text = BCDate(ChangeFormatDate(mF1281_606.f128_date))
'      Else
'         mskF128_DATE_P4.Text = ChangeFormatDate(mF1281_606.f128_date)
'      End If
            
'      mF1281_606.CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
'      txtCONSIGN_LOC.Text = mF1281_606.CONSIGN_LOC
            
      '#################### OPTION #######################
'      mF1281_606.F020_id = gSASc.SASDGetValue(rcode, "F020_ID")
'      If Trim$(mF1281_606.F020_id) <> "" Then
'         txtFORM_TYPE.Text = "ใบขอเบิกข้ามศูนย์เครื่องจักรกล"
'      End If
      
'      mF1281_606.F020_NO = gSASc.SASDGetValue(rcode, "F020_NO")
'      If Trim$(mF1281_606.F020_NO) <> "" Then
'         txtNO.Text = mF1281_606.F020_NO
'      End If
'
'      mF1281_606.F020_DATE = gSASc.SASDGetValue(rcode, "F020_DATE")
'      If Trim$(mF1281_606.F020_DATE) <> "" Then
'         mskDATE_P6.Text = BCDate(ChangeFormatDate(mF1281_606.F020_DATE))
'      End If
            
'      mF1281_606.PART_TYPE = gSASc.SASDGetValue(rcode, "PART_TYPE")
'      txtPart_type.Text = mF1281_606.PART_TYPE
      
'      mF1281_606.PART_REQ_ID = gSASc.SASDGetValue(rcode, "PART_REQ_ID")
'      If Trim$(mF1281_606.PART_REQ_ID) <> "" Then
'         txtFORM_TYPE.Text = "ใบเบิก"
'      End If
'
'      mF1281_606.DOC_NO = gSASc.SASDGetValue(rcode, "DOC_NO")
'      If Trim$(mF1281_606.DOC_NO) <> "" Then
'         txtNO.Text = mF1281_606.DOC_NO
'      End If
            
'      mF1281_606.DOC_DATE = gSASc.SASDGetValue(rcode, "DOC_DATE")
'      If Trim$(mF1281_606.DOC_DATE) <> "" Then
'         mskDATE_P6.Text = BCDate(ChangeFormatDate(mF1281_606.DOC_DATE))
'      End If
'
'      mF1281_606.SERVICE_PRIVATE_ID = gSASc.SASDGetValue(rcode, "SERVICE_PRIVATE_ID")
'      If Trim$(mF1281_606.SERVICE_PRIVATE_ID) <> "" Then
'         txtFORM_TYPE.Text = "ใบบันทึกงานซ่อม"
'      End If
'
'      mF1281_606.START_DATE = gSASc.SASDGetValue(rcode, "START_DATE")
'      If Trim$(mF1281_606.START_DATE) <> "" Then
'         mskDATE_P6.Text = BCDate(ChangeFormatDate(mF1281_606.START_DATE))
'      End If
      
   LoadData_Committee = True

BEFORE_EXIT:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   'Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Committee")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function



Private Function Change_Data(strTEMP As String) As String
On Error GoTo ErrHandle

   If strTEMP = gCommittee_res.Chairman Then
      Change_Data = gCommittee_res.Chairman_Name
   ElseIf strTEMP = gCommittee_res.Committee Then
      Change_Data = gCommittee_res.Committee_Name
   ElseIf strTEMP = gCommittee_res.Operate Then
      Change_Data = gCommittee_res.OPERATE_NAME
   Else
      Change_Data = strTEMP
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_Data")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function




