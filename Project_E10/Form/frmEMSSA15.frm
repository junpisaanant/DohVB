VERSION 5.00
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSA15 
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5335
      TabIndex        =   119
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   15
      TabIndex        =   14
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1345
      TabIndex        =   15
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2675
      TabIndex        =   17
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9040
      TabIndex        =   21
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4005
      TabIndex        =   18
      Top             =   6660
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   15
      TabIndex        =   24
      Top             =   0
      Width           =   11655
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   120
         TabIndex        =   8
         Top             =   1890
         Width           =   2385
         _ExtentX        =   4207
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
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   405
         Left            =   120
         TabIndex        =   107
         Top             =   6150
         Width           =   11400
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   510
            TabIndex        =   108
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3360
            TabIndex        =   109
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
            Left            =   6330
            TabIndex        =   110
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   9450
            TabIndex        =   111
            TabStop         =   0   'False
            Top             =   60
            Width           =   1900
            _ExtentX        =   3360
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5610
            TabIndex        =   115
            Top             =   60
            Width           =   675
         End
         Begin VB.Label lblUpdateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8490
            TabIndex        =   114
            Top             =   60
            Width           =   885
         End
         Begin VB.Label lblCreateDatetime 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2670
            TabIndex        =   113
            Top             =   60
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   30
            TabIndex        =   112
            Top             =   60
            Width           =   435
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5930
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin VB.CommandButton cmdF1281No 
         Caption         =   "..."
         Height          =   315
         Left            =   3420
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   5930
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF1281No 
         Height          =   315
         Left            =   1300
         TabIndex        =   0
         Top             =   300
         Width           =   2100
         _ExtentX        =   3704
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
      Begin EMS.SmartTextBox txtProcureMethod 
         Height          =   315
         Left            =   2760
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   675
         Width           =   3540
         _ExtentX        =   6244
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
      Begin EMS.SmartTextBox txtOfficeMatType 
         Height          =   315
         Left            =   1300
         TabIndex        =   4
         Top             =   1050
         Width           =   2100
         _ExtentX        =   3704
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
      Begin EMS.SmartTextBox txtConsignLoc 
         Height          =   315
         Left            =   8010
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1425
         Width           =   3525
         _ExtentX        =   6218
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
      Begin EMS.SmartTextBox txtF128No 
         Height          =   315
         Left            =   8010
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   675
         Width           =   2100
         _ExtentX        =   3704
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   4900
         TabIndex        =   2
         Top             =   300
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF102No 
         Height          =   315
         Left            =   8010
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   1050
         Width           =   2100
         _ExtentX        =   3704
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
      Begin EMS.SmartTextBox txtReqType 
         Height          =   315
         Left            =   1300
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   675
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   4900
         TabIndex        =   5
         Top             =   1050
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF101No 
         Height          =   315
         Left            =   8010
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   300
         Width           =   2100
         _ExtentX        =   3704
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
      Begin EMS.SmartTextBox txtSupplierName 
         Height          =   315
         Left            =   1305
         TabIndex        =   53
         TabStop         =   0   'False
         Top             =   1425
         Width           =   4920
         _ExtentX        =   8678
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
      Begin EMS.SmartTextBox txtF101Date 
         Height          =   315
         Left            =   10530
         TabIndex        =   116
         TabStop         =   0   'False
         Top             =   300
         Width           =   1005
         _ExtentX        =   1773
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
      Begin EMS.SmartTextBox txtF128Date 
         Height          =   315
         Left            =   10530
         TabIndex        =   117
         TabStop         =   0   'False
         Top             =   675
         Width           =   1005
         _ExtentX        =   1773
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
      Begin EMS.SmartTextBox txtF102Date 
         Height          =   315
         Left            =   10530
         TabIndex        =   118
         TabStop         =   0   'False
         Top             =   1050
         Width           =   1005
         _ExtentX        =   1773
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
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3900
         Index           =   1
         Left            =   120
         TabIndex        =   6
         Top             =   2250
         Width           =   11460
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   10935
            Style           =   1  'Graphical
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   1065
            Width           =   375
         End
         Begin EMS.SmartTextBox txtPlanCode 
            Height          =   315
            Left            =   5310
            TabIndex        =   11
            Top             =   1065
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtMoneyCode 
            Height          =   315
            Left            =   5310
            TabIndex        =   13
            Top             =   1815
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtPlanName 
            Height          =   690
            Left            =   1950
            TabIndex        =   10
            Top             =   690
            Width           =   3330
            _ExtentX        =   5874
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1950
            TabIndex        =   9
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   4
            Left            =   9905
            TabIndex        =   16
            Top             =   1065
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtFundCode 
            Height          =   315
            Left            =   5310
            TabIndex        =   12
            Top             =   1440
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtActCode 
            Height          =   315
            Left            =   5310
            TabIndex        =   57
            Top             =   2565
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtBudgetCode 
            Height          =   315
            Left            =   5310
            TabIndex        =   58
            Top             =   2940
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtFundReservNo 
            Height          =   315
            Left            =   5310
            TabIndex        =   59
            Top             =   3315
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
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
         Begin EMS.SmartTextBox txtActName 
            Height          =   315
            Left            =   1950
            TabIndex        =   60
            Top             =   2565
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
         Begin EMS.SmartTextBox txtBudgetName 
            Height          =   315
            Left            =   1950
            TabIndex        =   61
            Top             =   2940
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
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   7800
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   690
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtGFNo 
            Height          =   315
            Left            =   7800
            TabIndex        =   67
            Top             =   1065
            Width           =   1350
            _ExtentX        =   2381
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
         Begin EMS.SmartTextBox txtPONo 
            Height          =   315
            Left            =   7800
            TabIndex        =   68
            Top             =   1440
            Width           =   3510
            _ExtentX        =   6191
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
         Begin VB.Label lblBaht 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            Height          =   195
            Left            =   9210
            TabIndex        =   65
            Top             =   690
            Width           =   285
         End
         Begin VB.Label lblPONo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่ PO"
            Height          =   195
            Left            =   7095
            TabIndex        =   64
            Top             =   1440
            Width           =   630
         End
         Begin VB.Label lblGFNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่ GF"
            Height          =   195
            Left            =   7110
            TabIndex        =   63
            Top             =   1065
            Width           =   615
         End
         Begin VB.Label lblAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "จำนวนเงิน"
            Height          =   195
            Left            =   6960
            TabIndex        =   62
            Top             =   690
            Width           =   765
         End
         Begin VB.Label lblFundReserveNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่เอกสารสำรองเงิน"
            Height          =   195
            Left            =   285
            TabIndex        =   56
            Top             =   3315
            Width           =   1575
         End
         Begin VB.Label lblBudget 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสงบประมาณ"
            Height          =   195
            Left            =   810
            TabIndex        =   55
            Top             =   2940
            Width           =   1050
         End
         Begin VB.Label lblAct 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสกิจกรรมหลัก"
            Height          =   195
            Left            =   690
            TabIndex        =   54
            Top             =   2565
            Width           =   1170
         End
         Begin VB.Label lblFund 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสศูนย์ต้นทุน"
            Height          =   195
            Left            =   780
            TabIndex        =   51
            Top             =   1440
            Width           =   1080
         End
         Begin VB.Label lblBudgetYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ปีงบประมาณ"
            Height          =   195
            Left            =   990
            TabIndex        =   39
            Top             =   330
            Width           =   870
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ลงวันที่"
            Height          =   195
            Index           =   4
            Left            =   9375
            TabIndex        =   38
            Top             =   1065
            Width           =   480
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัส"
            Height          =   195
            Left            =   5835
            TabIndex        =   37
            Top             =   390
            Width           =   285
         End
         Begin VB.Label lblRelateBudget 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายการผูกพันงบประมาณ"
            Height          =   195
            Left            =   105
            TabIndex        =   36
            Top             =   2190
            Width           =   1755
         End
         Begin VB.Label lblMoney 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสแหล่งของเงิน"
            Height          =   195
            Left            =   660
            TabIndex        =   35
            Top             =   1815
            Width           =   1200
         End
         Begin VB.Label lblPlan 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "แผนงาน"
            Height          =   195
            Left            =   1245
            TabIndex        =   34
            Top             =   690
            Width           =   615
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   3900
         Index           =   0
         Left            =   120
         TabIndex        =   69
         Top             =   2265
         Width           =   11460
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   10830
            Style           =   1  'Graphical
            TabIndex        =   126
            TabStop         =   0   'False
            Top             =   840
            Width           =   375
         End
         Begin VB.Frame fraCommittee 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายชื่อคณะกรรมการตรวจรับพัสดุ"
            Height          =   1815
            Left            =   195
            TabIndex        =   86
            Top             =   255
            Width           =   5955
            Begin EMS.SmartTextBox txtCommittee1Pos 
               Height          =   315
               Left            =   2200
               TabIndex        =   87
               TabStop         =   0   'False
               Top             =   570
               Width           =   1900
               _ExtentX        =   3360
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
            Begin EMS.SmartTextBox txtCommittee2Pos 
               Height          =   315
               Left            =   2200
               TabIndex        =   88
               TabStop         =   0   'False
               Top             =   945
               Width           =   1900
               _ExtentX        =   3360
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
            Begin EMS.SmartTextBox txtCommittee3Pos 
               Height          =   315
               Left            =   2200
               TabIndex        =   89
               TabStop         =   0   'False
               Top             =   1320
               Width           =   1900
               _ExtentX        =   3360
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
            Begin EMS.SmartTextBox txtCommittee1Res 
               Height          =   315
               Left            =   4130
               TabIndex        =   90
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
            Begin EMS.SmartTextBox txtCommittee2Res 
               Height          =   315
               Left            =   4125
               TabIndex        =   91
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
            Begin EMS.SmartTextBox txtCommittee3Res 
               Height          =   315
               Left            =   4130
               TabIndex        =   92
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
            Begin EMS.SmartTextBox txtCommittee1Name 
               Height          =   315
               Left            =   270
               TabIndex        =   93
               TabStop         =   0   'False
               Top             =   570
               Width           =   1900
               _ExtentX        =   3360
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
            Begin EMS.SmartTextBox txtCommittee2Name 
               Height          =   315
               Left            =   270
               TabIndex        =   94
               TabStop         =   0   'False
               Top             =   945
               Width           =   1900
               _ExtentX        =   3360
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
            Begin EMS.SmartTextBox txtCommittee3Name 
               Height          =   315
               Left            =   270
               TabIndex        =   95
               TabStop         =   0   'False
               Top             =   1320
               Width           =   1900
               _ExtentX        =   3360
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
            Begin VB.Label lblCommitteeName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชื่อ"
               Height          =   195
               Left            =   1140
               TabIndex        =   101
               Top             =   270
               Width           =   195
            End
            Begin VB.Label lblCommitteePos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ตำแหน่ง"
               Height          =   195
               Left            =   2895
               TabIndex        =   100
               Top             =   270
               Width           =   600
            End
            Begin VB.Label lblCommittee1Seq 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "1"
               Height          =   195
               Left            =   120
               TabIndex        =   99
               Top             =   570
               Width           =   75
            End
            Begin VB.Label lblCommittee2Seq 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "2"
               Height          =   195
               Left            =   90
               TabIndex        =   98
               Top             =   945
               Width           =   90
            End
            Begin VB.Label lblCommittee3Seq 
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "3"
               Height          =   195
               Left            =   90
               TabIndex        =   97
               Top             =   1320
               Width           =   90
            End
            Begin VB.Label lblCommitteeRes 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ความรับผิดชอบ"
               Height          =   195
               Left            =   4455
               TabIndex        =   96
               Top             =   270
               Width           =   1080
            End
         End
         Begin VB.Frame fraConsignee 
            BackColor       =   &H00E8EFE0&
            Caption         =   "สำหรับเจ้าหน้าที่หน่วยงานผู้รับพัสดุ"
            Height          =   1380
            Left            =   195
            TabIndex        =   78
            Top             =   2265
            Width           =   5955
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   3
               Left            =   2805
               Style           =   1  'Graphical
               TabIndex        =   79
               TabStop         =   0   'False
               Top             =   930
               Width           =   375
            End
            Begin EMS.SmartTextBox txtConsigneePos 
               Height          =   315
               Left            =   3210
               TabIndex        =   80
               Top             =   555
               Width           =   2505
               _ExtentX        =   4419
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   3
               Left            =   1775
               TabIndex        =   81
               Top             =   930
               Width           =   1000
               _ExtentX        =   1773
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboConsigneeName 
               Height          =   315
               Left            =   230
               TabIndex        =   123
               Top             =   555
               Width           =   2950
               _ExtentX        =   5212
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
            Begin EMS.SmartTextBox txtJournalDate 
               Height          =   315
               Left            =   4710
               TabIndex        =   124
               TabStop         =   0   'False
               Top             =   930
               Width           =   1005
               _ExtentX        =   1773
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
            Begin VB.Label lblConsigneePos 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   4095
               TabIndex        =   85
               Top             =   255
               Width           =   600
            End
            Begin VB.Label lblConsigneeName 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชื่อ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   1530
               TabIndex        =   84
               Top             =   255
               Width           =   195
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "วันที่ตรวจรับ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   3
               Left            =   825
               TabIndex        =   83
               Top             =   930
               Width           =   885
            End
            Begin VB.Label lblJournalDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "วันที่บันทึก"
               Height          =   195
               Left            =   3885
               TabIndex        =   82
               Top             =   930
               Width           =   750
            End
         End
         Begin VB.Frame fraFine 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ค่าปรับ"
            Height          =   1620
            Left            =   6390
            TabIndex        =   70
            Top             =   2025
            Width           =   4815
            Begin VB.CheckBox chkFineFlag 
               BackColor       =   &H00E8EFE0&
               Caption         =   "มีค่าปรับ"
               Height          =   285
               Left            =   210
               TabIndex        =   125
               Top             =   270
               Width           =   1005
            End
            Begin VB.CommandButton cmdFine 
               Caption         =   "รายละเอียดค่าปรับ"
               Height          =   375
               Left            =   2820
               TabIndex        =   71
               Top             =   570
               Width           =   1800
            End
            Begin EMS.SmartTextBox txtF140Date 
               Height          =   315
               Left            =   1080
               TabIndex        =   72
               TabStop         =   0   'False
               Top             =   630
               Width           =   1005
               _ExtentX        =   1773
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
            Begin EMS.SmartTextBox txtF143Date 
               Height          =   315
               Left            =   1080
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   1005
               Width           =   1005
               _ExtentX        =   1773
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
            Begin EMS.SmartTextBox txtFineAmount 
               Height          =   315
               Left            =   3225
               TabIndex        =   74
               TabStop         =   0   'False
               Top             =   1005
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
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
            Begin VB.Label lblF140Date 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "พ. 1-40 วันที่"
               Height          =   195
               Left            =   135
               TabIndex        =   77
               Top             =   630
               Width           =   870
            End
            Begin VB.Label lblF143Date 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "พ. 1-43 วันที่"
               Height          =   195
               Left            =   135
               TabIndex        =   76
               Top             =   1005
               Width           =   870
            End
            Begin VB.Label lblFineAmount 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "รวมค่าปรับ"
               Height          =   195
               Left            =   2415
               TabIndex        =   75
               Top             =   1005
               Width           =   765
            End
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   7110
            TabIndex        =   102
            Top             =   1200
            Width           =   4095
            _ExtentX        =   7223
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
         Begin EMS.SmartTextBox txtMofDocNo 
            Height          =   315
            Left            =   7110
            TabIndex        =   103
            Top             =   840
            Width           =   1905
            _ExtentX        =   3360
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   9800
            TabIndex        =   127
            Top             =   840
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "วันที่ฎีกา"
            Height          =   195
            Index           =   2
            Left            =   9150
            TabIndex        =   106
            Top             =   840
            Width           =   600
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   6345
            TabIndex        =   105
            Top             =   1200
            Width           =   675
         End
         Begin VB.Label lblMofDocNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "เลขที่ฎีกา"
            Height          =   195
            Left            =   6375
            TabIndex        =   104
            Top             =   840
            Width           =   645
         End
      End
      Begin VB.Label lblSupplierName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ขาย/ผู้รับจ้าง"
         Height          =   195
         Left            =   255
         TabIndex        =   52
         Top             =   1485
         Width           =   990
      End
      Begin VB.Label lblF101No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบขอซื้อ/จ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6720
         TabIndex        =   50
         Top             =   360
         Width           =   1245
      End
      Begin VB.Label lblF101Date 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10170
         TabIndex        =   49
         Top             =   360
         Width           =   315
      End
      Begin VB.Label lblF128Date 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10170
         TabIndex        =   47
         Top             =   735
         Width           =   315
      End
      Begin VB.Label lblProcureMethod 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "โดยวิธี"
         Height          =   195
         Left            =   2180
         TabIndex        =   45
         Top             =   735
         Width           =   465
      End
      Begin VB.Label lblF102No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบเบิก-จ่ายเลขที่"
         Height          =   195
         Left            =   6810
         TabIndex        =   44
         Top             =   1110
         Width           =   1155
      End
      Begin VB.Label lblF128No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบสั่งซื้อ/สั่งจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6570
         TabIndex        =   42
         Top             =   735
         Width           =   1395
      End
      Begin VB.Label lblConsignLoc 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ตรวจรับแล้วส่งพัสดุไปที่"
         Height          =   195
         Left            =   6315
         TabIndex        =   31
         Top             =   1485
         Width           =   1650
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันสิ้นสุดการส่งมอบ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   3500
         TabIndex        =   30
         Top             =   1110
         Width           =   1350
      End
      Begin VB.Label lblF102Date 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10170
         TabIndex        =   29
         Top             =   1110
         Width           =   315
      End
      Begin VB.Label lblOfficeMatType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทสิ่งของ"
         Height          =   195
         Left            =   270
         TabIndex        =   28
         Top             =   1110
         Width           =   975
      End
      Begin VB.Label lblReqType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จัดซื้อ / จัดจ้าง"
         Height          =   195
         Left            =   255
         TabIndex        =   27
         Top             =   735
         Width           =   990
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   4370
         TabIndex        =   26
         Top             =   360
         Width           =   480
      End
      Begin VB.Label lblF1281No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ใบตรวจรับเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   360
         Width           =   1125
      End
   End
   Begin VB.CommandButton cmdSearchF128 
      Caption         =   "เอกสาร พ.1-28"
      Height          =   375
      Left            =   7710
      TabIndex        =   20
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancelReqSpend 
      Caption         =   "ยกเลิกส่งหักงบฯ"
      Height          =   375
      Left            =   7995
      TabIndex        =   122
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdReqSpend 
      Caption         =   "ส่งหักงบฯ"
      Height          =   375
      Left            =   7995
      TabIndex        =   121
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdApprovePurchase 
      Caption         =   "ตรวจรับ"
      Height          =   375
      Left            =   6665
      TabIndex        =   19
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancelPurchase 
      Caption         =   "ยกเลิกตรวจรับ"
      Height          =   375
      Left            =   6665
      TabIndex        =   120
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10370
      TabIndex        =   23
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10370
      TabIndex        =   22
      Top             =   6660
      Width           =   1300
   End
End
Attribute VB_Name = "frmEMSSA15"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA15"
Private Const SCREEN_ID = "EMSSA15"
Private Const TITLE_NAME = "การตรวจรับพัสดุ (พ.1-28/1)"

Public Event UnloadForm()

Private WithEvents frmA16 As frmEMSSA16
Attribute frmA16.VB_VarHelpID = -1

Private Const TAB_CONSIGNEE_NAME As String = "สำหรับเจ้าหน้าที่หน่วยงานผู้รับพัสดุ"
Private Const TAB_CONTRACT_NAME As String = "สำหรับเจ้าหน้าที่หน่วยงานผู้ทำสัญญา/ใบสั่ง"

Private Const CA_TAB_CONSIGNEE As Integer = 0
Private Const CA_TAB_CONTRACT As Integer = 1

Private Const CA_F128_1_DATE As Integer = 0
Private Const CA_EXPIRE_DATE As Integer = 1
Private Const CA_MOF_DOC_DATE As Integer = 2
Private Const CA_CONSIGNEE_DATE As Integer = 3
Private Const CA_GF_DATE As Integer = 4

Private Const SVO_UPD_ACC_STATUS_REQ_SPEND As String = "A"
Private Const SVO_UPD_ACC_STATUS_CANCEL_REQ_SPEND As String = "C"

Private Const FIELD_F128_1_NO As String = "F128_1_NO"

Private Const MAX_ACT_CODE As Integer = 36

Private mMainMode As Enum_ScrMode

Private mF128ID As String
Private mF1281No As String
Private mSupplierID As String
Private mF140ID As String
Private mF143ID As String
Private mDocStatus As String
Private mDebitStatus As String
Private mFineFlag As String
Private mFlagApprovePurchase As Boolean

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


'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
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

   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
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

Private Sub frmA16_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Set frmA16 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmA16_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearData
   Call SetSmartTab(CA_TAB_CONSIGNEE)
   
   mMainMode = Add
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtF1281No.Enabled And txtF1281No.Visible Then
      txtF1281No.SetFocus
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mFlagApprovePurchase = False
   
   mMainMode = Edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   mLock.UnlockUI
   If txtF1281No.Enabled And txtF1281No.Visible Then
      txtF1281No.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_DELETE) Then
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SearchClick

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim mVSP As SVSP
   Dim frmPrev As frmPreview
   Dim clsRpt As clsRptEMSFA06
   
   Set frmPrev = New frmPreview
   Load frmPrev
   
   Set clsRpt = New clsRptEMSFA06
   Set clsRpt.P_VSP = frmPrev.mSVSP
   clsRpt.P_F128_ID = mF128ID
   
   If Not clsRpt.Preview Then
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(frmPrev, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mVSP Is Nothing Then Set mVSP = Nothing
   If Not frmPrev Is Nothing Then Set frmPrev = Nothing
   If Not clsRpt Is Nothing Then Set clsRpt = Nothing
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

Private Sub cmdApprovePurchase_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mFlagApprovePurchase = True
   
   mMainMode = Edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   Call SetSmartTab(CA_TAB_CONSIGNEE)
   mLock.UnlockUI
   If cboConsigneeName.Enabled And cboConsigneeName.Visible Then
      cboConsigneeName.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprovePurchase_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelPurchase_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_CANCEL_APPROVE) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelPurchase_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReqSpend_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_CONFIRM) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReqSpend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelReqSpend_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ExecuteData(EX_CANCEL_CONFIRM) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelReqSpend_Click")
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
   
   Dim frmSearchF128 As frmEMSSA46
   
   Set frmSearchF128 = New frmEMSSA46
   frmSearchF128.P_FLAG_FOR_F128_1 = True
   frmSearchF128.Show vbModal

   If Not frmSearchF128.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

   mF128ID = frmSearchF128.P_F128_ID

   If Not GetF128 Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Select Case mMainMode
      Case Add
         If Not ExecuteData(EX_INSERT) Then
            GoTo BEFORE_EXIT
         End If
         
      Case Edit
         If Not mFlagApprovePurchase Then
            If Not ExecuteData(EX_UPDATE) Then
               GoTo BEFORE_EXIT
            End If
         Else
            If Not ExecuteData(EX_APPROVE) Then
               GoTo BEFORE_EXIT
            End If
         End If
         
   End Select
   
   mFlagApprovePurchase = False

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Select Case mMainMode
      Case Add
         Call ClearData
         
         mMainMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
      Case Edit
         txtF1281No.Text = mF1281No
         Call ClearData(True)
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   mFlagApprovePurchase = False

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   RaiseEvent UnloadForm
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF1281No_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SearchClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF1281No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled And mskDate(Index).Visible Then
      mskDate(Index).SetFocus
   End If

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

Private Sub cmdFine_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim blnDebitStatus As Boolean
   
   Set frmA16 = New frmEMSSA16
   Select Case mDebitStatus
      Case DEBIT_STATUS_YES, DEBIT_STATUS_CLOSE
         blnDebitStatus = True
      Case Else
         blnDebitStatus = False
   End Select
            
   frmA16.SetParentForm = Me
   Call frmA16.InitSA19(mF128ID, gUser.ORG_ID, mSupplierID, mF140ID, mF143ID, txtF1281No.Text, mskDate(CA_F128_1_DATE).Text, txtF101No.Text _
                           , txtF101Date.Text, txtF128No.Text, txtF128Date.Text _
                           , mskDate(CA_EXPIRE_DATE).Text, txtSupplierName.Text, blnDebitStatus)
   
   Load frmA16
   
   Call Openform_Child(frmA16, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFine_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboConsigneeName_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtConsigneePos.Text = cboConsigneeName.Position
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboConsigneeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboConsigneeName_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtConsigneePos.Text = cboConsigneeName.Position

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboConsigneeName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkFineFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Select Case chkFineFlag.value
      Case checked
         cmdFine.Enabled = True
      Case Unchecked
         cmdFine.Enabled = False
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkFineFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetSmartTab(Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData(True)
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281No_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF1281No.Text, lblF1281No.Caption, 1, 20, True, False) Then
      mLock.UnlockUI
      If txtF1281No.Enabled And txtF1281No.Visible Then
         txtF1281No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_CONSIGNEE)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281No_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboConsigneeName.Clone = gCboOfficer
   cboConsigneeName.LockLevel = cbsOffice
   
   txtBudgetYear.InputStyle = eNumberOnly
   
   txtFineAmount.alignment = vbRightJustify
   txtAmount.alignment = vbRightJustify
   
   txtF1281No.MaxLength = 20
   txtOfficeMatType.MaxLength = 40
   txtMofDocNo.MaxLength = 20
   txtRemark.MaxLength = 250
   txtConsigneePos.MaxLength = 100
   txtBudgetYear.MaxLength = 4
   txtPlanName.MaxLength = 100
   txtPlanCode.MaxLength = 16
   txtFundCode.MaxLength = 16
   txtMoneyCode.MaxLength = 16
   txtActName.MaxLength = 100
   'txtActCode.MaxLength = 36
   txtBudgetName.MaxLength = 100
   txtBudgetCode.MaxLength = 16
   txtFundReservNo.MaxLength = 20
   txtGFNo.MaxLength = 20
   txtPONo.MaxLength = 20
   
   txtBudgetYear.MaxValue = 9999
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtF1281No.tabIndex = Index
   Index = Index + 1
   cmdF1281No.tabIndex = Index
   Index = Index + 1
   mskDate(CA_F128_1_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_F128_1_DATE).tabIndex = Index
   Index = Index + 1
   txtF101No.tabIndex = Index
   Index = Index + 1
   txtF101Date.tabIndex = Index
   Index = Index + 1
   txtReqType.tabIndex = Index
   Index = Index + 1
   txtProcureMethod.tabIndex = Index
   Index = Index + 1
   txtSupplierName.tabIndex = Index
   Index = Index + 1
   txtF128No.tabIndex = Index
   Index = Index + 1
   txtF128Date.tabIndex = Index
   Index = Index + 1
   txtOfficeMatType.tabIndex = Index
   Index = Index + 1
   txtF102No.tabIndex = Index
   Index = Index + 1
   txtF102Date.tabIndex = Index
   Index = Index + 1
   mskDate(CA_EXPIRE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_EXPIRE_DATE).tabIndex = Index
   Index = Index + 1
   txtConsignLoc.tabIndex = Index
   Index = Index + 1
   SmartTab.tabIndex = Index
   Index = Index + 1
   txtCommittee1Name.tabIndex = Index
   Index = Index + 1
   txtCommittee1Pos.tabIndex = Index
   Index = Index + 1
   txtCommittee1Res.tabIndex = Index
   Index = Index + 1
   txtCommittee2Name.tabIndex = Index
   Index = Index + 1
   txtCommittee2Pos.tabIndex = Index
   Index = Index + 1
   txtCommittee2Res.tabIndex = Index
   Index = Index + 1
   txtCommittee3Name.tabIndex = Index
   Index = Index + 1
   txtCommittee3Pos.tabIndex = Index
   Index = Index + 1
   txtCommittee3Res.tabIndex = Index
   Index = Index + 1
   txtMofDocNo.tabIndex = Index
   Index = Index + 1
   mskDate(CA_MOF_DOC_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_MOF_DOC_DATE).tabIndex = Index
   Index = Index + 1
   txtRemark.tabIndex = Index
   Index = Index + 1
   cboConsigneeName.tabIndex = Index
   Index = Index + 1
   txtConsigneePos.tabIndex = Index
   Index = Index + 1
   mskDate(CA_CONSIGNEE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_CONSIGNEE_DATE).tabIndex = Index
   Index = Index + 1
   txtJournalDate.tabIndex = Index
   Index = Index + 1
   chkFineFlag.tabIndex = Index
   Index = Index + 1
   txtF140Date.tabIndex = Index
   Index = Index + 1
   cmdFine.tabIndex = Index
   Index = Index + 1
   txtF143Date.tabIndex = Index
   Index = Index + 1
   txtFineAmount.tabIndex = Index
   Index = Index + 1
   txtBudgetYear.tabIndex = Index
   Index = Index + 1
   txtPlanName.tabIndex = Index
   Index = Index + 1
   txtPlanCode.tabIndex = Index
   Index = Index + 1
   txtFundCode.tabIndex = Index
   Index = Index + 1
   txtMoneyCode.tabIndex = Index
   Index = Index + 1
   txtActName.tabIndex = Index
   Index = Index + 1
   txtActCode.tabIndex = Index
   Index = Index + 1
   txtBudgetName.tabIndex = Index
   Index = Index + 1
   txtBudgetCode.tabIndex = Index
   Index = Index + 1
   txtFundReservNo.tabIndex = Index
   Index = Index + 1
   txtAmount.tabIndex = Index
   Index = Index + 1
   txtGFNo.tabIndex = Index
   Index = Index + 1
   mskDate(CA_GF_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_GF_DATE).tabIndex = Index
   Index = Index + 1
   txtPONo.tabIndex = Index
   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   cmdApprovePurchase.tabIndex = Index
   Index = Index + 1
   cmdCancelPurchase.tabIndex = Index
   Index = Index + 1
   cmdReqSpend.tabIndex = Index
   Index = Index + 1
   cmdCancelReqSpend.tabIndex = Index
   Index = Index + 1
   cmdSearchF128.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdF1281No.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdApprovePurchase.tag = "APPROVE_PURCHASE"
   cmdCancelPurchase.tag = "CANCEL_PURCHASE"
   cmdReqSpend.tag = "REQ_SPEND"
   cmdCancelReqSpend.tag = "CANCEL_REQ_SPEND"
   Call InitForm_Style(Me)
   
   SmartTab.AddMenu TAB_CONSIGNEE_NAME
   SmartTab.AddMenu TAB_CONTRACT_NAME
   SmartTab.ShowMenu
   Call SetSmartTab(CA_TAB_CONSIGNEE)
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional ByVal pClearOption As Boolean = False)
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If pClearOption Then
            If obj.Name <> txtF1281No.Name Then
               obj.Text = ""
               obj.tag = ""
               obj.id = ""
            End If
         Else
            obj.Text = ""
            obj.tag = ""
            obj.id = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
         obj.tag = ""
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = Unchecked
      End If
   Next
   
   mF128ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub SetSmartTab(Index As Integer)
On Error GoTo ErrHandle
   
   SmartTab.Click_Tab (Index)
   
   Select Case Index
      Case 0
         fraTab(CA_TAB_CONSIGNEE).Visible = True
         fraTab(CA_TAB_CONTRACT).Visible = False
         
      Case 1
         fraTab(CA_TAB_CONSIGNEE).Visible = False
         fraTab(CA_TAB_CONTRACT).Visible = True
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSmartTab")
   Err.Raise gErrhandler.LastErrNo, "SetSmartTab", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   Select Case mMainMode
      ' INITIAL
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF1281No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF1281No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F128_1_DATE).ForeColor = CONST_TEXT_BLACK
         lblDate(CA_EXPIRE_DATE).ForeColor = CONST_TEXT_BLACK
         lblConsigneeName.ForeColor = CONST_TEXT_BLACK
         lblConsigneePos.ForeColor = CONST_TEXT_BLACK
         lblDate(CA_CONSIGNEE_DATE).ForeColor = CONST_TEXT_BLACK
         
         txtF1281No.Locked = False
         cmdFine.Enabled = False
         cmdApprovePurchase.Visible = False
         cmdCancelPurchase.Visible = False
         cmdReqSpend.Visible = False
         cmdCancelReqSpend.Visible = False
         cmdSearchF128.Visible = False
         
      ' READY
      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame And Not TypeOf obj Is SmartTextBox Then
               obj.Enabled = False
            ElseIf TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
            If obj.Name = "cmdAdd" Or obj.Name = "cmdEdit" Or obj.Name = "cmdDelete" _
            Or obj.Name = "cmdSearch" Or obj.Name = "cmdPrint" Or obj.Name = "cmdExit" _
            Or obj.Name = "SmartTab" Or obj.Name = "cmdF1281No" Then
               obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         lblF1281No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F128_1_DATE).ForeColor = CONST_TEXT_BLACK
         lblDate(CA_EXPIRE_DATE).ForeColor = CONST_TEXT_BLACK
         lblConsigneeName.ForeColor = CONST_TEXT_BLACK
         lblConsigneePos.ForeColor = CONST_TEXT_BLACK
         lblDate(CA_CONSIGNEE_DATE).ForeColor = CONST_TEXT_BLACK
         
         txtF1281No.Locked = False
         
         Select Case mDocStatus
            Case E10_DOC_STATUS_NO
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
               cmdApprovePurchase.Visible = True
               cmdApprovePurchase.Enabled = cBoolTag(cmdApprovePurchase.tag)
               cmdCancelPurchase.Visible = False
               cmdCancelPurchase.Enabled = False
               cmdReqSpend.Visible = True
               cmdReqSpend.Enabled = False
               cmdCancelReqSpend.Visible = False
               cmdCancelReqSpend.Enabled = False
               
               Select Case mFineFlag
                  Case FLAG_Y
                     chkFineFlag.Enabled = False
                     cmdFine.Enabled = True
                  Case FLAG_N
                     chkFineFlag.Enabled = True
                     cmdFine.Enabled = False
               End Select
               
            Case E10_DOC_STATUS_YES
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
               Select Case mDebitStatus
                  Case DEBIT_STATUS_NO
                     cmdApprovePurchase.Visible = False
                     cmdApprovePurchase.Enabled = False
                     cmdCancelPurchase.Visible = True
                     cmdCancelPurchase.Enabled = cBoolTag(cmdCancelPurchase.tag)
                     cmdReqSpend.Visible = True
                     cmdReqSpend.Enabled = cBoolTag(cmdReqSpend.tag)
                     cmdCancelReqSpend.Visible = False
                     cmdCancelReqSpend.Enabled = False
                     
                     Select Case mFineFlag
                        Case FLAG_Y
                           chkFineFlag.Enabled = False
                           cmdFine.Enabled = True
                        Case FLAG_N
                           chkFineFlag.Enabled = True
                           cmdFine.Enabled = False
                     End Select
                     
                  Case DEBIT_STATUS_YES
                     cmdApprovePurchase.Visible = False
                     cmdApprovePurchase.Enabled = False
                     cmdCancelPurchase.Visible = True
                     cmdCancelPurchase.Enabled = False
                     cmdReqSpend.Visible = False
                     cmdReqSpend.Enabled = False
                     cmdCancelReqSpend.Visible = True
                     cmdCancelReqSpend.Enabled = cBoolTag(cmdCancelReqSpend.tag)
                     
                     chkFineFlag.Enabled = False
                     cmdFine.Enabled = True
                     
                  Case DEBIT_STATUS_CLOSE
                     cmdApprovePurchase.Visible = False
                     cmdApprovePurchase.Enabled = False
                     cmdCancelPurchase.Visible = True
                     cmdCancelPurchase.Enabled = False
                     cmdReqSpend.Visible = False
                     cmdReqSpend.Enabled = False
                     cmdCancelReqSpend.Visible = True
                     cmdCancelReqSpend.Enabled = False
                     
                     chkFineFlag.Enabled = False
                     cmdFine.Enabled = True
                     
               End Select
         End Select
         
         cmdSearchF128.Visible = False
         
      ' ADD
      Case Add
         lblF1281No.ForeColor = CONST_TEXT_RED
         lblDate(CA_F128_1_DATE).ForeColor = CONST_TEXT_BLUE
         lblDate(CA_EXPIRE_DATE).ForeColor = CONST_TEXT_BLUE
         lblConsigneeName.ForeColor = CONST_TEXT_BLACK
         lblConsigneePos.ForeColor = CONST_TEXT_BLACK
         lblDate(CA_CONSIGNEE_DATE).ForeColor = CONST_TEXT_BLACK
         
         txtF1281No.Locked = True
         cmdF1281No.Enabled = False
         mskDate(CA_F128_1_DATE).Enabled = False
         cmdDate(CA_F128_1_DATE).Enabled = False
         txtOfficeMatType.Locked = False
         mskDate(CA_EXPIRE_DATE).Enabled = True
         cmdDate(CA_EXPIRE_DATE).Enabled = True
         txtMofDocNo.Locked = False
         mskDate(CA_MOF_DOC_DATE).Enabled = True
         cmdDate(CA_MOF_DOC_DATE).Enabled = True
         txtRemark.Locked = False
         cboConsigneeName.Enabled = False
         txtConsigneePos.Locked = True
         mskDate(CA_CONSIGNEE_DATE).Enabled = False
         cmdDate(CA_CONSIGNEE_DATE).Enabled = False
         chkFineFlag.Enabled = False
         cmdFine.Enabled = False
         
         txtBudgetYear.Locked = False
         txtPlanName.Locked = False
         txtPlanCode.Locked = True
         txtFundCode.Locked = True
         txtMoneyCode.Locked = True
         txtActName.Locked = False
         txtActCode.Locked = True
         txtBudgetName.Locked = False
         txtBudgetCode.Locked = False
         txtFundReservNo.Locked = False
         txtGFNo.Locked = False
         mskDate(CA_GF_DATE).Enabled = True
         cmdDate(CA_GF_DATE).Enabled = True
         txtPONo.Locked = False
         
         cmdApprovePurchase.Visible = False
         cmdCancelPurchase.Visible = False
         cmdReqSpend.Visible = False
         cmdCancelReqSpend.Visible = False
         cmdSearchF128.Visible = True
         cmdSearchF128.Enabled = True
         
      ' EDIT
      Case Edit
         If Not mFlagApprovePurchase Then
            lblF1281No.ForeColor = CONST_TEXT_RED
            lblDate(CA_F128_1_DATE).ForeColor = CONST_TEXT_BLUE
            lblDate(CA_EXPIRE_DATE).ForeColor = CONST_TEXT_BLUE
            lblConsigneeName.ForeColor = CONST_TEXT_BLACK
            lblConsigneePos.ForeColor = CONST_TEXT_BLACK
            lblDate(CA_CONSIGNEE_DATE).ForeColor = CONST_TEXT_BLACK
            
            txtF1281No.Locked = True
            cmdF1281No.Enabled = False
            mskDate(CA_F128_1_DATE).Enabled = False
            cmdDate(CA_F128_1_DATE).Enabled = False
            txtOfficeMatType.Locked = False
            mskDate(CA_EXPIRE_DATE).Enabled = True
            cmdDate(CA_EXPIRE_DATE).Enabled = True
            txtMofDocNo.Locked = False
            mskDate(CA_MOF_DOC_DATE).Enabled = True
            cmdDate(CA_MOF_DOC_DATE).Enabled = True
            txtRemark.Locked = False
            cboConsigneeName.Enabled = False
            txtConsigneePos.Locked = True
            mskDate(CA_CONSIGNEE_DATE).Enabled = False
            cmdDate(CA_CONSIGNEE_DATE).Enabled = False
            chkFineFlag.Enabled = False
            cmdFine.Enabled = False
            
            txtBudgetYear.Locked = False
            txtPlanName.Locked = False
            txtPlanCode.Locked = True
            txtFundCode.Locked = True
            txtMoneyCode.Locked = True
            txtActName.Locked = False
            txtActCode.Locked = True
            txtBudgetName.Locked = False
            txtBudgetCode.Locked = False
            txtFundReservNo.Locked = False
            txtGFNo.Locked = False
            mskDate(CA_GF_DATE).Enabled = True
            cmdDate(CA_GF_DATE).Enabled = True
            txtPONo.Locked = False
            
            cmdApprovePurchase.Visible = False
            cmdCancelPurchase.Visible = False
            cmdReqSpend.Visible = False
            cmdCancelReqSpend.Visible = False
            cmdSearchF128.Visible = False
         Else
            lblF1281No.ForeColor = CONST_TEXT_BLACK
            lblDate(CA_F128_1_DATE).ForeColor = CONST_TEXT_BLACK
            lblDate(CA_EXPIRE_DATE).ForeColor = CONST_TEXT_BLACK
            lblConsigneeName.ForeColor = CONST_TEXT_BLUE
            lblConsigneePos.ForeColor = CONST_TEXT_BLUE
            lblDate(CA_CONSIGNEE_DATE).ForeColor = CONST_TEXT_BLUE
            
            txtF1281No.Locked = True
            cmdF1281No.Enabled = False
            mskDate(CA_F128_1_DATE).Enabled = False
            cmdDate(CA_F128_1_DATE).Enabled = False
            txtOfficeMatType.Locked = True
            mskDate(CA_EXPIRE_DATE).Enabled = False
            cmdDate(CA_EXPIRE_DATE).Enabled = False
            txtMofDocNo.Locked = True
            mskDate(CA_MOF_DOC_DATE).Enabled = False
            cmdDate(CA_MOF_DOC_DATE).Enabled = False
            txtRemark.Locked = True
            cboConsigneeName.Enabled = True
            txtConsigneePos.Locked = False
            mskDate(CA_CONSIGNEE_DATE).Enabled = True
            cmdDate(CA_CONSIGNEE_DATE).Enabled = True
            chkFineFlag.Enabled = False
            cmdFine.Enabled = False
            
            txtBudgetYear.Locked = True
            txtPlanName.Locked = True
            txtPlanCode.Locked = True
            txtFundCode.Locked = True
            txtMoneyCode.Locked = True
            txtActName.Locked = True
            txtActCode.Locked = True
            txtBudgetName.Locked = True
            txtBudgetCode.Locked = True
            txtFundReservNo.Locked = True
            txtGFNo.Locked = True
            mskDate(CA_GF_DATE).Enabled = False
            cmdDate(CA_GF_DATE).Enabled = False
            txtPONo.Locked = True
            
            cmdEdit.Visible = False
            cmdApprovePurchase.Visible = True
            cmdApprovePurchase.Enabled = False
            cmdCancelPurchase.Visible = False
            cmdReqSpend.Visible = False
            cmdCancelReqSpend.Visible = False
            cmdSearchF128.Visible = False
         End If
         
         
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frmSearch As frmEMSSA47
   
   Set frmSearch = New frmEMSSA47
   frmSearch.Show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   txtF1281No.Text = frmSearch.P_F128_1_NO
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetSmartTab(CA_TAB_CONSIGNEE)
   
BEFORE_EXIT:
   If Not frmSearch Is Nothing Then Unload frmSearch: Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Function DecodeReqType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case F101_REQ_TYPE_REC_PAY
         DecodeReqType = F128_REQ_TYPE_REC_PAY_DESC
      Case F101_REQ_TYPE_STOCK
         DecodeReqType = F128_REQ_TYPE_STOCK_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReqType")
   Err.Raise gErrhandler.LastErrNo, "DecodeReqType", gErrhandler.LastErrMsg
End Function

Private Function DecodeProcureMethod(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case PROCURE_METHOD_DEAL
         DecodeProcureMethod = PROCURE_METHOD_DEAL_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "DecodeProcureMethod", gErrhandler.LastErrMsg
End Function

Private Function DecodeCommitteeRes(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case COMMITTEE_RES_A
         DecodeCommitteeRes = COMMITTEE_RES_A_DESC
      Case COMMITTEE_RES_B
         DecodeCommitteeRes = COMMITTEE_RES_B_DESC
      Case COMMITTEE_RES_C
         DecodeCommitteeRes = COMMITTEE_RES_C_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeCommittee3Res")
   Err.Raise gErrhandler.LastErrNo, "DecodeCommittee3Res", gErrhandler.LastErrMsg
End Function

Private Function ValidateMainData() As Boolean
On Error GoTo ErrHandle
   
   ValidateMainData = False
   
   If Not AccValidate_Lengh(txtF1281No.Text, lblF1281No.Caption, 1, 20, True, True) Then
      mLock.UnlockUI
      If txtF1281No.Enabled And txtF1281No.Visible Then
         txtF1281No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_F128_1_DATE).Text, "วันที่ใบตรวจรับ", True, True) Then
      mLock.UnlockUI
      If mskDate(CA_F128_1_DATE).Enabled And mskDate(CA_F128_1_DATE).Visible Then
         mskDate(CA_F128_1_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CA_F128_1_DATE).Text, txtF128Date.Text, "วันที่ใบตรวจรับ", "วันที่ใบสั่งซื้อสั่งจ้าง", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate(CA_F128_1_DATE).Enabled And mskDate(CA_F128_1_DATE).Visible Then
         mskDate(CA_F128_1_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(mF128ID) = 0 Then
      MsgBox GetMsg(Reguire_OptionButton, "เอกสาร พ.1-28"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdSearchF128.Enabled And cmdSearchF128.Visible Then
         cmdSearchF128.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatType.Text, lblOfficeMatType.Caption, 1, 40, False, True) Then
      mLock.UnlockUI
      If txtOfficeMatType.Enabled And txtOfficeMatType.Visible Then
         txtOfficeMatType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_EXPIRE_DATE).Text, lblDate(CA_EXPIRE_DATE).Caption, True, False) Then
      mLock.UnlockUI
      If mskDate(CA_EXPIRE_DATE).Enabled And mskDate(CA_EXPIRE_DATE).Visible Then
         mskDate(CA_EXPIRE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CA_EXPIRE_DATE).Text, mskDate(CA_F128_1_DATE).Text, lblDate(CA_EXPIRE_DATE).Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDate(CA_EXPIRE_DATE).Enabled And mskDate(CA_EXPIRE_DATE).Visible Then
         mskDate(CA_EXPIRE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' TAB สำหรับเจ้าหน้าที่หน่วยงานผู้รับพัสดุ
   If Not AccValidate_Lengh(txtMofDocNo.Text, lblMofDocNo.Caption, 1, 20, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONSIGNEE)
      If txtMofDocNo.Enabled And txtMofDocNo.Visible Then
         txtMofDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_MOF_DOC_DATE).Text, lblDate(CA_MOF_DOC_DATE).Caption, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONSIGNEE)
      If mskDate(CA_MOF_DOC_DATE).Enabled And mskDate(CA_MOF_DOC_DATE).Visible Then
         mskDate(CA_MOF_DOC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_MOF_DOC_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_MOF_DOC_DATE).Text, mskDate(CA_F128_1_DATE).Text, lblDate(CA_MOF_DOC_DATE).Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_CONSIGNEE)
         If mskDate(CA_MOF_DOC_DATE).Enabled And mskDate(CA_MOF_DOC_DATE).Visible Then
            mskDate(CA_MOF_DOC_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtRemark.Text, lblRemark.Caption, 1, 250, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONSIGNEE)
      If txtRemark.Enabled And txtRemark.Visible Then
         txtRemark.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ' TAB สำหรับเจ้าหน้าที่หน่วยงานผู้ทำสัญญา/ใบสั่ง
   If Not AccValidate_Lengh(txtBudgetYear.Text, lblBudgetYear.Caption, 4, 4, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtBudgetYear.Enabled And txtBudgetYear.Visible Then
         txtBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtPlanName.Text, "แผนงาน", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtPlanName.Enabled And txtPlanName.Visible Then
         txtPlanName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtPlanCode.Text, "รหัสแผนงาน", 1, 16, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtPlanCode.Enabled And txtPlanCode.Visible Then
         txtPlanCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtFundCode.Text, "รหัสศูนย์ต้นทุน", 1, 16, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtFundCode.Enabled And txtFundCode.Visible Then
         txtFundCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtMoneyCode.Text, "รหัสแหล่งของเงิน", 1, 16, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtMoneyCode.Enabled And txtMoneyCode.Visible Then
         txtMoneyCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtActName.Text, "กิจกรรมหลัก", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtActName.Enabled And txtActName.Visible Then
         txtActName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtActCode.Text, "รหัสกิจกรมมหลัก", 1, MAX_ACT_CODE, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtActCode.Enabled And txtActCode.Visible Then
         txtActCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBudgetName.Text, "งบประมาณ", 1, 100, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtBudgetName.Enabled And txtBudgetName.Visible Then
         txtBudgetName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBudgetCode.Text, "รหัสงบประมาณ", 1, 16, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtBudgetCode.Enabled And txtBudgetCode.Visible Then
         txtBudgetCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtFundReservNo.Text, lblFundReserveNo.Caption, 1, 20, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtFundReservNo.Enabled And txtFundReservNo.Visible Then
         txtFundReservNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtGFNo.Text, lblGFNo.Caption, 1, 20, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtGFNo.Enabled And txtGFNo.Visible Then
         txtGFNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_GF_DATE).Text, "วันที่ GF ", False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If mskDate(CA_GF_DATE).Enabled And mskDate(CA_GF_DATE).Visible Then
         mskDate(CA_GF_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(CA_GF_DATE).Text <> gConstMskDate Then
      If Not AccValidate_Date_Compare(mskDate(CA_GF_DATE).Text, mskDate(CA_F128_1_DATE).Text, "วันที่ GF ", "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
         mLock.UnlockUI
         Call SetSmartTab(CA_TAB_CONTRACT)
         If mskDate(CA_GF_DATE).Enabled And mskDate(CA_GF_DATE).Visible Then
            mskDate(CA_GF_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Lengh(txtPONo.Text, lblPONo.Caption, 1, 20, False, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONTRACT)
      If txtPONo.Enabled And txtPONo.Visible Then
         txtPONo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateApprovePurchase() As Boolean
On Error GoTo ErrHandle
   
   Dim clsValidateOfficer As clsValidateCboOfficer
   
   ValidateApprovePurchase = False
   
   If Not AccValidate_Lengh(cboConsigneeName.Text, "ชื่อเจ้าหน้าที่รับพัสดุ", 1, 100, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONSIGNEE)
      If cboConsigneeName.Enabled And cboConsigneeName.Visible Then
         cboConsigneeName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtConsigneePos.Text, "ตำแหน่งเจ้าหน้าที่รับพัสดุ", 1, 100, True, False) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONSIGNEE)
      If txtConsigneePos.Enabled And txtConsigneePos.Visible Then
         txtConsigneePos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_CONSIGNEE_DATE).Text, lblDate(CA_CONSIGNEE_DATE).Caption, True, True) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONSIGNEE)
      If mskDate(CA_CONSIGNEE_DATE).Enabled And mskDate(CA_CONSIGNEE_DATE).Visible Then
         mskDate(CA_CONSIGNEE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDate(CA_CONSIGNEE_DATE).Text, mskDate(CA_F128_1_DATE).Text, lblDate(CA_CONSIGNEE_DATE).Caption, "วันที่ใบตรวจรับ", DATECMP_LESSER) Then
      mLock.UnlockUI
      Call SetSmartTab(CA_TAB_CONSIGNEE)
      If mskDate(CA_CONSIGNEE_DATE).Enabled And mskDate(CA_CONSIGNEE_DATE).Visible Then
         mskDate(CA_CONSIGNEE_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Set clsValidateOfficer = New clsValidateCboOfficer
   Call clsValidateOfficer.AddCombo(cboConsigneeName)
   If Not clsValidateOfficer.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateApprovePurchase = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateApprovePurchase")
   Err.Raise gErrhandler.LastErrNo, "ValidateApprovePurchase", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   LoadData = False
   
   If Not GetF128_1 Then
      mLock.UnlockUI
      If txtF1281No.Enabled And txtF1281No.Visible Then
         txtF1281No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ExecuteData(ByVal pExecuteMode As Enum_ExecuteMode) As Boolean
On Error GoTo ErrHandle
   
   ExecuteData = False
   
   Select Case pExecuteMode
      Case EX_INSERT
         If Not ValidateMainData Then
            GoTo BEFORE_EXIT
         End If

         If Not InsertF128_1 Then
            GoTo BEFORE_EXIT
         End If

         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_UPDATE
         If Not ValidateMainData Then
            GoTo BEFORE_EXIT
         End If

         If Not UpdateF128_1 Then
            GoTo BEFORE_EXIT
         End If

         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_DELETE
         If MsgBox(GetMsg(Delete_Data_Confirm, "ใบตรวจรับพัสดุ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If

         If Not DeleteF128_1 Then
            GoTo BEFORE_EXIT
         End If

         Call ClearData

         mMainMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
      
      Case EX_APPROVE
         If Not ValidateApprovePurchase Then
            GoTo BEFORE_EXIT
         End If
         
         If Not ApprovePurchase Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_CANCEL_APPROVE
         If MsgBox(GetMsg(Confirmation, "ยกเลิกตรวจรับ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CancelPurchase Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_CONFIRM
         If MsgBox(GetMsg(Confirmation, "ส่งหักงบฯ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not UpdateF101AccStatus(SVO_UPD_ACC_STATUS_REQ_SPEND) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
      Case EX_CANCEL_CONFIRM
         If MsgBox(GetMsg(Confirmation, "ยกเลิกส่งหักงบฯ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not UpdateF101AccStatus(SVO_UPD_ACC_STATUS_CANCEL_REQ_SPEND) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not LoadData Then
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   ExecuteData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExecuteData")
   Err.Raise gErrhandler.LastErrNo, "ExecuteData", gErrhandler.LastErrMsg
End Function

Private Function GetF128() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim strOrgID As String
   Dim strF128ID As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim tmpData As String
   
   GetF128 = False
   
   strServiceName = "E10_GetF128"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF128ID = mF128ID
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mF128ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   txtF128No.Text = SASDGetValue(gSaSc, lngSout, "F128_NO")
   txtF128Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F128_DATE"))
   
   txtF1281No.Text = txtF128No.Text
   mskDate(0).Text = txtF128Date.Text
   
   txtF101No.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   txtF101Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   txtF102No.Text = SASDGetValue(gSaSc, lngSout, "F102_NO")
   txtF102Date.Text = SASDGetValue(gSaSc, lngSout, "F102_DATE")
   
   txtReqType.Text = DecodeReqType(SASDGetValue(gSaSc, lngSout, "REQ_TYPE"))
'   txtProcureMethod.Text = DecodeProcureMethod(SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD"))
   txtProcureMethod.Text = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD_DESC")
   txtSupplierName.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   txtConsignLoc.Text = SASDGetValue(gSaSc, lngSout, "CONSIGN_LOC")
   
   txtCommittee1Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   txtCommittee1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   txtCommittee1Res.Text = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE1_RES"))
   txtCommittee2Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   txtCommittee2Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   txtCommittee2Res.Text = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE2_RES"))
   txtCommittee3Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   txtCommittee3Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   txtCommittee3Res.Text = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE3_RES"))
   
   txtAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "TOT_AMOUNT"))

'--------------- GET F101_EX ------------- 20/01/2555
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ACC_TABLE_RCNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "ACC_TABLE_CCNT"))

   If lngRowCount > 0 Then
      Set cls = New clsPipeData
      ReDim pData(GDCOL.C_COUNT) As String
      With cls
         If Not .init(gSaSc, ColumnPipe, lngRowCount, GDCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
         
         Call .SetValue(GDCOL.C_PLAN_CODE, "A_PLAN_CODE")
         Call .SetValue(GDCOL.C_PROJECT_CODE, "A_PROJECT_CODE")
         Call .SetValue(GDCOL.C_FUND_CODE, "A_FUND_CODE")
         Call .SetValue(GDCOL.C_MONEY_CODE, "A_MONEY_CODE")
         
         Call .SetValue(GDCOL.C_EXP_GROUP_NAME, "A_EXP_GROUP_NAME")
         Call .SetValue(GDCOL.C_ACC_CODE, "A_ACC_CODE")
         Call .SetValue(GDCOL.C_ACC_NAME, "A_ACC_NAME")
         
         Call .SetValue(GDCOL.C_RESERVE_AMT, "A_RESERVE_AMT")
   
         For i = 1 To lngRowCount
            
            pData(GDCOL.C_PLAN_CODE) = .GetValue(GDCOL.C_PLAN_CODE)
            pData(GDCOL.C_PROJECT_CODE) = .GetValue(GDCOL.C_PROJECT_CODE)
            pData(GDCOL.C_FUND_CODE) = .GetValue(GDCOL.C_FUND_CODE)
            pData(GDCOL.C_MONEY_CODE) = .GetValue(GDCOL.C_MONEY_CODE)
            
            pData(GDCOL.C_EXP_GROUP_NAME) = .GetValue(GDCOL.C_EXP_GROUP_NAME)
            
            tmpData = .GetValue(GDCOL.C_ACC_CODE)
            
            If (Len(pData(GDCOL.C_ACC_CODE) & tmpData) + IIf(i > 1, 1, 0)) > MAX_ACT_CODE Then
               tmpData = ""
            End If
         
            If pData(GDCOL.C_ACC_CODE) <> "" And tmpData <> "" Then
               pData(GDCOL.C_ACC_CODE) = pData(GDCOL.C_ACC_CODE) & ","
            End If
            
            pData(GDCOL.C_ACC_CODE) = pData(GDCOL.C_ACC_CODE) & tmpData
            pData(GDCOL.C_ACC_NAME) = .GetValue(GDCOL.C_ACC_NAME)
            
            pData(GDCOL.C_RESERVE_AMT) = .GetValue(GDCOL.C_RESERVE_AMT)
               
         Next i
         
         txtPlanCode.Text = pData(GDCOL.C_PLAN_CODE)
         txtFundCode.Text = pData(GDCOL.C_FUND_CODE)
         txtMoneyCode.Text = pData(GDCOL.C_MONEY_CODE)
         
         txtActCode.Text = pData(GDCOL.C_ACC_CODE)
         
      End With
      
   End If
'--------------- GET F101_EX ------------- 20/01/2555
   
   GetF128 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF128")
   Err.Raise gErrhandler.LastErrNo, "GetF128", gErrhandler.LastErrMsg
End Function

Private Function GetF128_1() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmp As String
   Dim strF102No As String
   Dim strF102Date As String
   
   Dim strOrgID As String
   Dim strF1281No As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim tmpData As String
   
   GetF128_1 = False
   
   strServiceName = "E10_GetF128_1"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF1281No = txtF1281No.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_NO", strF1281No) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   txtF1281No.Text = SASDGetValue(gSaSc, lngSout, "F128_1_NO")
   mF1281No = txtF1281No.Text
   mF128ID = SASDGetValue(gSaSc, lngSout, "F128_ID")
   mskDate(CA_F128_1_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F128_1_DATE"))
   txtF128No.Text = SASDGetValue(gSaSc, lngSout, "F128_NO")
   txtF128Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F128_DATE"))
   txtF101No.Text = SASDGetValue(gSaSc, lngSout, "F101_NO")
   txtF101Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F101_DATE"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   strF102No = ""
   strF102Date = ""
   For i = 0 To lngRowCount - 1
      If Len(strF102No) <> 0 Then
         strF102No = strF102No & ", "
         strF102Date = strF102Date & ", "
      End If
      
      strTmp = SASDGetValue_Array(gSaSc, lngSout, "F102_NO", i)
      strF102No = strF102No & strTmp
      strTmp = ThaiDate(SASDGetValue_Array(gSaSc, lngSout, "F102_DATE", i))
      strF102Date = strF102Date & strTmp
   Next i
   
   txtF102No.Text = strF102No
   txtF102Date.Text = strF102Date
   
   txtReqType.Text = DecodeReqType(SASDGetValue(gSaSc, lngSout, "REQ_TYPE"))
'   txtProcureMethod.Text = DecodeProcureMethod(SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD"))
   txtProcureMethod.Text = SASDGetValue(gSaSc, lngSout, "PROCURE_METHOD_DESC")
   mSupplierID = SASDGetValue(gSaSc, lngSout, "SUPPLIER_ID")
   txtSupplierName.Text = SASDGetValue(gSaSc, lngSout, "SUPPLIER_NAME")
   txtOfficeMatType.Text = SASDGetValue(gSaSc, lngSout, "OFFICE_MAT_TYPE")
   mskDate(CA_EXPIRE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "EXPIRE_DATE"))
   txtConsignLoc.Text = SASDGetValue(gSaSc, lngSout, "CONSIGN_LOC")
   
   txtCommittee1Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_NAME")
   txtCommittee1Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE1_POS")
   txtCommittee1Res.Text = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE1_RES"))
   txtCommittee2Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_NAME")
   txtCommittee2Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE2_POS")
   txtCommittee2Res.Text = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE2_RES"))
   txtCommittee3Name.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_NAME")
   txtCommittee3Pos.Text = SASDGetValue(gSaSc, lngSout, "COMMITTEE3_POS")
   txtCommittee3Res.Text = DecodeCommitteeRes(SASDGetValue(gSaSc, lngSout, "COMMITTEE3_RES"))
   txtMofDocNo.Text = SASDGetValue(gSaSc, lngSout, "MOF_DOC_NO")
   mskDate(CA_MOF_DOC_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "MOF_DOC_DATE"), , True)
   txtRemark.Text = SASDGetValue(gSaSc, lngSout, "REMARK")
   cboConsigneeName.Text = SASDGetValue(gSaSc, lngSout, "CONSIGNEE_NAME")
   txtConsigneePos.Text = SASDGetValue(gSaSc, lngSout, "CONSIGNEE_POS")
   mskDate(CA_CONSIGNEE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CONSIGNEE_DATE"), , True)
   txtJournalDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "JOURNAL_DATETIME"))
   
   mFineFlag = SASDGetValue(gSaSc, lngSout, "FINE_FLAG")
   Select Case mFineFlag
      Case FLAG_Y
         chkFineFlag.value = checked
      Case FLAG_N
         chkFineFlag.value = Unchecked
   End Select
   
   mF140ID = SASDGetValue(gSaSc, lngSout, "F140_ID")
   txtF140Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F140_DATE"))
   mF143ID = SASDGetValue(gSaSc, lngSout, "F143_ID")
   txtF143Date.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "F143_DATE"))
   strTmp = SASDGetValue(gSaSc, lngSout, "FINE_AMOUNT")
   txtFineAmount.Text = IIf(Len(strTmp) = 0, "", Format_Number(strTmp))
   
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   txtPlanName.Text = SASDGetValue(gSaSc, lngSout, "PLAN_NAME")
   txtPlanCode.Text = SASDGetValue(gSaSc, lngSout, "PLAN_CODE")
   txtFundCode.Text = SASDGetValue(gSaSc, lngSout, "FUND_CODE")
   txtMoneyCode.Text = SASDGetValue(gSaSc, lngSout, "MONEY_CODE")
   txtActName.Text = SASDGetValue(gSaSc, lngSout, "ACT_NAME")
   txtActCode.Text = SASDGetValue(gSaSc, lngSout, "ACT_CODE")
   txtBudgetName.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_NAME")
   txtBudgetCode.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_CODE")
   txtFundReservNo.Text = SASDGetValue(gSaSc, lngSout, "FUND_RESERVE_NO")
   txtAmount.Text = Format_Number(SASDGetValue(gSaSc, lngSout, "AMOUNT"))
   txtGFNo.Text = SASDGetValue(gSaSc, lngSout, "GF_NO")
   mskDate(CA_GF_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "GF_DATE"), , True)
   txtPONo.Text = SASDGetValue(gSaSc, lngSout, "PO_NO")
   
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   mDebitStatus = SASDGetValue(gSaSc, lngSout, "DEBIT_STATUS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))

'--------------- GET F101_EX ------------- 20/01/2555

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ACC_TABLE_RCNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "ACC_TABLE_CCNT"))

   If lngRowCount > 0 Then
      Set cls = New clsPipeData
      ReDim pData(GDCOL.C_COUNT) As String
      With cls
         If Not .init(gSaSc, ColumnPipe, lngRowCount, GDCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
         
         Call .SetValue(GDCOL.C_PLAN_CODE, "A_PLAN_CODE")
         Call .SetValue(GDCOL.C_PROJECT_CODE, "A_PROJECT_CODE")
         Call .SetValue(GDCOL.C_FUND_CODE, "A_FUND_CODE")
         Call .SetValue(GDCOL.C_MONEY_CODE, "A_MONEY_CODE")
         
         Call .SetValue(GDCOL.C_EXP_GROUP_NAME, "A_EXP_GROUP_NAME")
         Call .SetValue(GDCOL.C_ACC_CODE, "A_ACC_CODE")
         Call .SetValue(GDCOL.C_ACC_NAME, "A_ACC_NAME")
         
         Call .SetValue(GDCOL.C_RESERVE_AMT, "A_RESERVE_AMT")
   
         For i = 1 To lngRowCount
         
            pData(GDCOL.C_PLAN_CODE) = .GetValue(GDCOL.C_PLAN_CODE)
            pData(GDCOL.C_PROJECT_CODE) = .GetValue(GDCOL.C_PROJECT_CODE)
            pData(GDCOL.C_FUND_CODE) = .GetValue(GDCOL.C_FUND_CODE)
            pData(GDCOL.C_MONEY_CODE) = .GetValue(GDCOL.C_MONEY_CODE)
            
            pData(GDCOL.C_EXP_GROUP_NAME) = .GetValue(GDCOL.C_EXP_GROUP_NAME)
            tmpData = .GetValue(GDCOL.C_ACC_CODE)
            
            If (Len(pData(GDCOL.C_ACC_CODE) & tmpData) + IIf(i > 1, 1, 0)) > MAX_ACT_CODE Then
               tmpData = ""
            End If
         
            If pData(GDCOL.C_ACC_CODE) <> "" And tmpData <> "" Then
               pData(GDCOL.C_ACC_CODE) = pData(GDCOL.C_ACC_CODE) & ","
            End If
            
            pData(GDCOL.C_ACC_CODE) = pData(GDCOL.C_ACC_CODE) & tmpData
            pData(GDCOL.C_ACC_NAME) = .GetValue(GDCOL.C_ACC_NAME)
            
            pData(GDCOL.C_RESERVE_AMT) = .GetValue(GDCOL.C_RESERVE_AMT)
               
         Next i
         
         txtPlanCode.Text = pData(GDCOL.C_PLAN_CODE)
         txtFundCode.Text = pData(GDCOL.C_FUND_CODE)
         txtMoneyCode.Text = pData(GDCOL.C_MONEY_CODE)
         
         txtActCode.Text = pData(GDCOL.C_ACC_CODE)
         
      End With
      
   End If

'--------------- GET F101_EX ------------- 20/01/2555

   GetF128_1 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetF128_1")
   Err.Raise gErrhandler.LastErrNo, "GetF128_1", gErrhandler.LastErrMsg
End Function

Private Function InsertF128_1() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF128ID As String
   Dim strOrgID As String
   Dim strF1281No As String
   Dim strF1281Date As String
   Dim strF1281BudgetYear As String
   Dim strOfficeMatType As String
   Dim strExpireDate As String
   Dim strMofDocNo As String
   Dim strMofDocDate As String
   Dim strRemark As String
   Dim strBudgetYear As String
   Dim strPlanCode As String
   Dim strPlanName As String
   Dim strFundCode As String
   Dim strMoneyCode As String
   Dim strActCode As String
   Dim strActName As String
   Dim strBudgetCode As String
   Dim strBudgetName As String
   Dim strFundReservNo As String
   Dim strAmount As String
   Dim strGFNo As String
   Dim strGFDate As String
   Dim strPONo As String
   
   InsertF128_1 = False
   
   strServiceName = "E10_InsF128_1"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF128ID = mF128ID
   strOrgID = gUser.ORG_ID
   strF1281No = Trim$(txtF1281No.Text)
   strF1281Date = DateDMY2YMD(mskDate(CA_F128_1_DATE).Text)
   strF1281BudgetYear = GetBudgetYear(mskDate(CA_F128_1_DATE).Text)
   strOfficeMatType = Trim$(txtOfficeMatType.Text)
   strExpireDate = DateDMY2YMD(mskDate(CA_EXPIRE_DATE).Text)
   strMofDocNo = Trim$(txtMofDocNo.Text)
   strMofDocDate = DateDMY2YMD(mskDate(CA_MOF_DOC_DATE).Text)
   strRemark = Trim$(txtRemark.Text)
   strBudgetYear = Trim$(txtBudgetYear.Text)
   strPlanCode = Trim$(txtPlanCode.Text)
   strPlanName = Trim$(txtPlanName.Text)
   strFundCode = Trim$(txtFundCode.Text)
   strMoneyCode = Trim$(txtMoneyCode.Text)
   strActCode = Trim$(txtActCode.Text)
   strActName = Trim$(txtActName.Text)
   strBudgetCode = Trim$(txtBudgetCode.Text)
   strBudgetName = Trim$(txtBudgetName.Text)
   strFundReservNo = Trim$(txtFundReservNo.Text)
   strAmount = Format_Number(txtAmount.Text, 2, False)
   strGFNo = Trim$(txtGFNo.Text)
   strGFDate = DateDMY2YMD(mskDate(CA_GF_DATE).Text)
   strPONo = Trim$(txtPONo.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_NO", strF1281No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_DATE", strF1281Date) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_BUDGET_YEAR", strF1281BudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE", strOfficeMatType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EXPIRE_DATE", strExpireDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MOF_DOC_NO", strMofDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MOF_DOC_DATE", strMofDocDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PLAN_CODE", strPlanCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PLAN_NAME", strPlanName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FUND_CODE", strFundCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MONEY_CODE", strMoneyCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACT_CODE", strActCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACT_NAME", strActName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_CODE", strBudgetCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_NAME", strBudgetName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FUND_RESERVE_NO", strFundReservNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "AMOUNT", strAmount) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "GF_NO", strGFNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "GF_DATE", strGFDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PO_NO", strPONo) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If lngRetCode = RET_DUPLICATE_DATA Then
         If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_F128_1_NO Then
            mLock.UnlockUI
            If txtF1281No.Enabled And txtF1281No.Visible Then
               txtF1281No.SetFocus
            End If
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   InsertF128_1 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertF128_1")
   Err.Raise gErrhandler.LastErrNo, "InsertF128_1", gErrhandler.LastErrMsg
End Function

Private Function UpdateF128_1() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF128ID As String
   Dim strOrgID As String
   Dim strF1281No As String
   Dim strF1281Date As String
   Dim strF1281BudgetYear As String
   Dim strOfficeMatType As String
   Dim strExpireDate As String
   Dim strMofDocNo As String
   Dim strMofDocDate As String
   Dim strRemark As String
   Dim strBudgetYear As String
   Dim strPlanCode As String
   Dim strPlanName As String
   Dim strFundCode As String
   Dim strMoneyCode As String
   Dim strActCode As String
   Dim strActName As String
   Dim strBudgetCode As String
   Dim strBudgetName As String
   Dim strFundReservNo As String
   Dim strAmount As String
   Dim strGFNo As String
   Dim strGFDate As String
   Dim strPONo As String
   
   UpdateF128_1 = False
   
   strServiceName = "E10_UpdF128_1"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF128ID = mF128ID
   strOrgID = gUser.ORG_ID
   strF1281No = Trim$(txtF1281No.Text)
   strF1281Date = DateDMY2YMD(mskDate(CA_F128_1_DATE).Text)
   strF1281BudgetYear = GetBudgetYear(mskDate(CA_F128_1_DATE).Text)
   strOfficeMatType = Trim$(txtOfficeMatType.Text)
   strExpireDate = DateDMY2YMD(mskDate(CA_EXPIRE_DATE).Text)
   strMofDocNo = Trim$(txtMofDocNo.Text)
   strMofDocDate = DateDMY2YMD(mskDate(CA_MOF_DOC_DATE).Text)
   strRemark = Trim$(txtRemark.Text)
   strBudgetYear = Trim$(txtBudgetYear.Text)
   strPlanCode = Trim$(txtPlanCode.Text)
   strPlanName = Trim$(txtPlanName.Text)
   strFundCode = Trim$(txtFundCode.Text)
   strMoneyCode = Trim$(txtMoneyCode.Text)
   strActCode = Trim$(txtActCode.Text)
   strActName = Trim$(txtActName.Text)
   strBudgetCode = Trim$(txtBudgetCode.Text)
   strBudgetName = Trim$(txtBudgetName.Text)
   strFundReservNo = Trim$(txtFundReservNo.Text)
   strAmount = Format_Number(txtAmount.Text, 2, False)
   strGFNo = Trim$(txtGFNo.Text)
   strGFDate = DateDMY2YMD(mskDate(CA_GF_DATE).Text)
   strPONo = Trim$(txtPONo.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_NO", strF1281No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_DATE", strF1281Date) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_1_BUDGET_YEAR", strF1281BudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE", strOfficeMatType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "EXPIRE_DATE", strExpireDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MOF_DOC_NO", strMofDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MOF_DOC_DATE", strMofDocDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PLAN_CODE", strPlanCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PLAN_NAME", strPlanName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FUND_CODE", strFundCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MONEY_CODE", strMoneyCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACT_CODE", strActCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACT_NAME", strActName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_CODE", strBudgetCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_NAME", strBudgetName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FUND_RESERVE_NO", strFundReservNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "AMOUNT", strAmount) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "GF_NO", strGFNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "GF_DATE", strGFDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PO_NO", strPONo) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      If lngRetCode = RET_DUPLICATE_DATA Then
         If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_F128_1_NO Then
            mLock.UnlockUI
            If txtF1281No.Enabled And txtF1281No.Visible Then
               txtF1281No.SetFocus
            End If
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   UpdateF128_1 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF128_1")
   Err.Raise gErrhandler.LastErrNo, "UpdateF128_1", gErrhandler.LastErrMsg
End Function

Private Function DeleteF128_1() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF128ID As String
   Dim strOrgID As String
   
   DeleteF128_1 = False
   
   strServiceName = "E10_DelF128_1"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF128ID = mF128ID
   strOrgID = gUser.ORG_ID
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteF128_1 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF128_1")
   Err.Raise gErrhandler.LastErrNo, "DeleteF128_1", gErrhandler.LastErrMsg
End Function

Private Function ApprovePurchase() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF128ID As String
   Dim strOrgID As String
   Dim strConsigneeName As String
   Dim strConsigneePos As String
   Dim strConsigneeDate As String
   Dim strRemark As String
   
   ApprovePurchase = False
   
   strServiceName = "E10_ApprovePurchase"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF128ID = mF128ID
   strOrgID = gUser.ORG_ID
   strConsigneeName = Trim$(cboConsigneeName.Text)
   strConsigneePos = Trim$(txtConsigneePos.Text)
   strConsigneeDate = DateDMY2YMD(mskDate(CA_CONSIGNEE_DATE).Text)
   strRemark = Trim$(txtRemark.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGNEE_NAME", strConsigneeName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGNEE_POS", strConsigneePos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CONSIGNEE_DATE", strConsigneeDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   ApprovePurchase = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprovePurchase")
   Err.Raise gErrhandler.LastErrNo, "ApprovePurchase", gErrhandler.LastErrMsg
End Function

Private Function CancelPurchase() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strF128ID As String
   Dim strOrgID As String
   Dim strRemark As String
   
   CancelPurchase = False
   
   strServiceName = "E10_CancelPurchase"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strF128ID = mF128ID
   strOrgID = gUser.ORG_ID
   strRemark = Trim$(txtRemark.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   CancelPurchase = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelPurchase")
   Err.Raise gErrhandler.LastErrNo, "CancelPurchase", gErrhandler.LastErrMsg
End Function

Private Function UpdateF101AccStatus(ByVal pServiceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strF128ID As String
   Dim strOrgID As String
   Dim strReqStatus As String
   
   UpdateF101AccStatus = False
   
   strServiceName = "E10_UpdF101AccStatus"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = pServiceOption
   strF128ID = mF128ID
   strOrgID = gUser.ORG_ID
   strReqStatus = REQ_STATUS_REQUEST_SPEND
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQ_STATUS", strReqStatus) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateF101AccStatus = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF101AccStatus")
   Err.Raise gErrhandler.LastErrNo, "UpdateF101AccStatus", gErrhandler.LastErrMsg
End Function
