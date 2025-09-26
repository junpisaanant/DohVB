VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS704 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7425
   ClientLeft      =   60
   ClientTop       =   1575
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
      TabIndex        =   118
      Top             =   6720
      Width           =   1600
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   6
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   1
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   2
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   5
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3525
      TabIndex        =   3
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   4665
      TabIndex        =   4
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   7
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   8
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1215
         Left            =   120
         TabIndex        =   19
         Top             =   180
         Width           =   11325
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   300
            Left            =   3270
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   8220
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Left            =   7215
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   540
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5870
            Style           =   1  'Graphical
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4770
            TabIndex        =   42
            Top             =   180
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1245
            TabIndex        =   45
            Top             =   180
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
         Begin EMS.SmartTextBox txtFromOrg 
            Height          =   315
            Left            =   1245
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   540
            Width           =   3600
            _ExtentX        =   6350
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
         Begin EMS.SmartTextBox txtToOrgName 
            Height          =   315
            Left            =   7590
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   540
            Width           =   3600
            _ExtentX        =   6350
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
         Begin EMS.SmartTextBox txtPeriod 
            Height          =   315
            Left            =   9195
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
            _ExtentX        =   556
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1245
            TabIndex        =   49
            Top             =   900
            Width           =   9945
            _ExtentX        =   17542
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
         Begin MSMask.MaskEdBox mskToOrgCode 
            Height          =   300
            Left            =   6465
            TabIndex        =   50
            Top             =   540
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   9555
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   180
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   7125
            TabIndex        =   52
            Top             =   180
            Width           =   1100
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบโอนย้ายเลขที่"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   90
            TabIndex        =   59
            Top             =   180
            Width           =   1125
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่เอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3885
            TabIndex        =   58
            Top             =   180
            Width           =   840
         End
         Begin VB.Label lblFromOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จากศูนย์ ฯ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   57
            Top             =   540
            Width           =   750
         End
         Begin VB.Label lblToOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงศูนย์ ฯ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5760
            TabIndex        =   56
            Top             =   540
            Width           =   660
         End
         Begin VB.Label lblPeriod 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งวด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8850
            TabIndex        =   55
            Top             =   180
            Width           =   270
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   525
            TabIndex        =   54
            Top             =   870
            Width           =   675
         End
         Begin VB.Label lblTransDate 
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
            Left            =   6450
            TabIndex        =   53
            Top             =   180
            Width           =   600
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   345
         Left            =   30
         TabIndex        =   9
         Top             =   6270
         Width           =   11385
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtCreateDateTime 
            Height          =   315
            Left            =   3420
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   30
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   6300
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtUpdateDateTime 
            Height          =   315
            Left            =   9360
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   0
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   180
            TabIndex        =   17
            Top             =   45
            Width           =   555
         End
         Begin VB.Label lblCreateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   16
            Top             =   45
            Width           =   855
         End
         Begin VB.Label lblUpdateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8430
            TabIndex        =   15
            Top             =   30
            Width           =   915
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5580
            TabIndex        =   14
            Top             =   45
            Width           =   735
         End
      End
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   150
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   1470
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
         Height          =   4365
         Index           =   1
         Left            =   150
         TabIndex        =   60
         Top             =   1860
         Width           =   11355
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   2510
            Picture         =   "frmEMSS704.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   65
            TabStop         =   0   'False
            Top             =   1185
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   2510
            Picture         =   "frmEMSS704.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   2370
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   2510
            Picture         =   "frmEMSS704.frx":0E00
            Style           =   1  'Graphical
            TabIndex        =   63
            TabStop         =   0   'False
            Top             =   3570
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   8150
            Picture         =   "frmEMSS704.frx":1500
            Style           =   1  'Graphical
            TabIndex        =   62
            TabStop         =   0   'False
            Top             =   1185
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   8150
            Picture         =   "frmEMSS704.frx":1C00
            Style           =   1  'Graphical
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   2400
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   1410
            TabIndex        =   66
            Top             =   1185
            Width           =   1100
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
            TabIndex        =   67
            Top             =   825
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   22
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
            TabIndex        =   68
            Top             =   2010
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   22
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
            Left            =   1410
            TabIndex        =   69
            Top             =   2370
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
            TabIndex        =   70
            Top             =   3210
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   22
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
            TabIndex        =   71
            Top             =   3570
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
            TabIndex        =   72
            Top             =   825
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   22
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
            Left            =   7050
            TabIndex        =   73
            Top             =   1185
            Width           =   1100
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
            TabIndex        =   74
            Top             =   2040
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   22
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
            Left            =   7065
            TabIndex        =   75
            Top             =   2400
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
            TabIndex        =   111
            Top             =   480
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
            TabIndex        =   112
            Top             =   1650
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
            TabIndex        =   113
            Top             =   2850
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
            TabIndex        =   114
            Top             =   480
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
            TabIndex        =   115
            Top             =   1680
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
         Begin VB.Label lblAuditSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   95
            Top             =   540
            Width           =   360
         End
         Begin VB.Label lblAudit 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   94
            Top             =   540
            Width           =   780
         End
         Begin VB.Label lblAuditPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   93
            Top             =   825
            Width           =   600
         End
         Begin VB.Label lblAuditDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   92
            Top             =   1185
            Width           =   315
         End
         Begin VB.Label lblAccDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   91
            Top             =   2370
            Width           =   315
         End
         Begin VB.Label lblAccSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   90
            Top             =   1710
            Width           =   360
         End
         Begin VB.Label lblAccPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   89
            Top             =   2010
            Width           =   600
         End
         Begin VB.Label lblAcc 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   88
            Top             =   1725
            Width           =   885
         End
         Begin VB.Label lblSendDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   87
            Top             =   3570
            Width           =   315
         End
         Begin VB.Label lblSenderSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   930
            TabIndex        =   86
            Top             =   2925
            Width           =   360
         End
         Begin VB.Label lblSenderPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   85
            Top             =   3210
            Width           =   600
         End
         Begin VB.Label lblSender 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   84
            Top             =   2925
            Width           =   570
         End
         Begin VB.Label lblApprDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6675
            TabIndex        =   83
            Top             =   1185
            Width           =   315
         End
         Begin VB.Label lblApprSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6630
            TabIndex        =   82
            Top             =   540
            Width           =   360
         End
         Begin VB.Label lblApprPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6390
            TabIndex        =   81
            Top             =   825
            Width           =   600
         End
         Begin VB.Label lblAppr 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9810
            TabIndex        =   80
            Top             =   540
            Width           =   525
         End
         Begin VB.Label lblHeadOff 
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้า ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   435
            Left            =   9840
            TabIndex        =   79
            Top             =   1650
            Width           =   1275
         End
         Begin VB.Label lblHeadOffPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6405
            TabIndex        =   78
            Top             =   2040
            Width           =   600
         End
         Begin VB.Label lblHeadOffSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6645
            TabIndex        =   77
            Top             =   1755
            Width           =   360
         End
         Begin VB.Label lblHeadOffDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6690
            TabIndex        =   76
            Top             =   2400
            Width           =   315
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   4365
         Index           =   0
         Left            =   150
         TabIndex        =   20
         Top             =   1860
         Width           =   11355
         Begin VB.Frame fraDetail 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   1275
            Left            =   30
            TabIndex        =   21
            Top             =   2985
            Width           =   11055
            Begin VB.CommandButton cmdMake 
               Caption         =   "..."
               Height          =   300
               Left            =   1785
               TabIndex        =   28
               TabStop         =   0   'False
               Top             =   90
               Width           =   315
            End
            Begin VB.CommandButton cmdEditItem 
               Caption         =   "แก้ไขรายการ"
               Height          =   315
               Left            =   9690
               TabIndex        =   27
               Top             =   435
               Width           =   1200
            End
            Begin VB.CommandButton cmdDeleteItem 
               Caption         =   "ลบรายการ"
               Height          =   315
               Left            =   9690
               TabIndex        =   26
               Top             =   795
               Width           =   1200
            End
            Begin VB.CommandButton cmdAddItem 
               Caption         =   "เพิ่มรายการ"
               Height          =   300
               Left            =   9705
               TabIndex        =   25
               Top             =   75
               Width           =   1200
            End
            Begin VB.CommandButton cmdPart 
               Caption         =   "..."
               Height          =   300
               Left            =   3090
               TabIndex        =   24
               TabStop         =   0   'False
               Top             =   480
               Width           =   315
            End
            Begin VB.CommandButton cmdCancelItem 
               Caption         =   "ยกเลิกรายการ"
               Height          =   300
               Left            =   9690
               TabIndex        =   23
               Top             =   810
               Visible         =   0   'False
               Width           =   1200
            End
            Begin VB.CommandButton cmdSaveItem 
               Caption         =   "บันทึกรายการ"
               Height          =   300
               Left            =   9690
               TabIndex        =   22
               Top             =   435
               Visible         =   0   'False
               Width           =   1200
            End
            Begin EMS.SmartTextBox txtPartCode 
               Height          =   315
               Left            =   1110
               TabIndex        =   29
               Top             =   480
               Width           =   1950
               _ExtentX        =   3440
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
            Begin EMS.SmartTextBox txtQuantity 
               Height          =   315
               Left            =   1110
               TabIndex        =   30
               Top             =   870
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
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
            Begin EMS.SmartTextBox txtPartName 
               Height          =   315
               Left            =   3465
               TabIndex        =   31
               TabStop         =   0   'False
               Top             =   480
               Width           =   5985
               _ExtentX        =   10557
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
            Begin EMS.SmartTextBox txtUnit 
               Height          =   315
               Left            =   3465
               TabIndex        =   32
               TabStop         =   0   'False
               Top             =   870
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   10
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
            Begin EMS.SmartTextBox txtMakeCode 
               Height          =   315
               Left            =   1110
               TabIndex        =   33
               Top             =   90
               Width           =   630
               _ExtentX        =   1111
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtMakeName 
               Height          =   315
               Left            =   2160
               TabIndex        =   34
               TabStop         =   0   'False
               Top             =   90
               Width           =   7290
               _ExtentX        =   12859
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
            Begin VB.Label lblMake 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสยี่ห้อ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   480
               TabIndex        =   38
               Top             =   90
               Width           =   585
            End
            Begin VB.Label lblPart 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   105
               TabIndex        =   37
               Top             =   480
               Width           =   960
            End
            Begin VB.Label lblQuantity 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   570
               TabIndex        =   36
               Top             =   870
               Width           =   495
            End
            Begin VB.Label lblUnit 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยนับ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2730
               TabIndex        =   35
               Top             =   870
               Width           =   645
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   2640
            Left            =   150
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   270
            Width           =   11055
            _ExtentX        =   19500
            _ExtentY        =   4657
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
            Column(1)       =   "frmEMSS704.frx":2300
            Column(2)       =   "frmEMSS704.frx":2468
            Column(3)       =   "frmEMSS704.frx":25B0
            Column(4)       =   "frmEMSS704.frx":2700
            Column(5)       =   "frmEMSS704.frx":2870
            Column(6)       =   "frmEMSS704.frx":29C4
            Column(7)       =   "frmEMSS704.frx":2AE8
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS704.frx":2C28
            FormatStyle(2)  =   "frmEMSS704.frx":2D84
            FormatStyle(3)  =   "frmEMSS704.frx":2E34
            FormatStyle(4)  =   "frmEMSS704.frx":2EE8
            FormatStyle(5)  =   "frmEMSS704.frx":2FC0
            FormatStyle(6)  =   "frmEMSS704.frx":3078
            ImageCount      =   0
            PrinterProperties=   "frmEMSS704.frx":3158
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   4365
         Index           =   2
         Left            =   150
         TabIndex        =   96
         Top             =   1860
         Width           =   11355
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   2510
            Picture         =   "frmEMSS704.frx":3330
            Style           =   1  'Graphical
            TabIndex        =   98
            TabStop         =   0   'False
            Top             =   1785
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Enabled         =   0   'False
            Height          =   315
            Index           =   8
            Left            =   7430
            Picture         =   "frmEMSS704.frx":3A30
            Style           =   1  'Graphical
            TabIndex        =   97
            TabStop         =   0   'False
            Top             =   1800
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   7
            Left            =   1410
            TabIndex        =   99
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
            TabIndex        =   100
            Top             =   1425
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   22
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
            TabIndex        =   101
            Top             =   1440
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   22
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
            Index           =   8
            Left            =   6330
            TabIndex        =   102
            Top             =   1800
            Width           =   1100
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
            TabIndex        =   116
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
            TabIndex        =   117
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
         Begin VB.Label lblStoreSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   960
            TabIndex        =   110
            Top             =   1095
            Width           =   360
         End
         Begin VB.Label lblStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4230
            TabIndex        =   109
            Top             =   1095
            Width           =   960
         End
         Begin VB.Label lblStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   108
            Top             =   1425
            Width           =   600
         End
         Begin VB.Label lblStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1005
            TabIndex        =   107
            Top             =   1785
            Width           =   315
         End
         Begin VB.Label lblHeadStoreDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5955
            TabIndex        =   106
            Top             =   1800
            Width           =   315
         End
         Begin VB.Label lblHeadStoreSign 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5910
            TabIndex        =   105
            Top             =   1095
            Width           =   360
         End
         Begin VB.Label lblHeadStorePosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5670
            TabIndex        =   104
            Top             =   1440
            Width           =   600
         End
         Begin VB.Label lblHeadStore 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   9120
            TabIndex        =   103
            Top             =   1095
            Width           =   810
         End
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7650
         TabIndex        =   119
         Top             =   1500
         Width           =   555
      End
   End
   Begin VB.CommandButton cmdUpdateStatus 
      Caption         =   "ยกเลิกการโอน"
      Height          =   300
      Index           =   1
      Left            =   5820
      TabIndex        =   120
      Top             =   6720
      Width           =   1600
   End
End
Attribute VB_Name = "frmEMSS704"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS704"
Private Const FORM_TITLE = "การโอนย้ายอะไหล่ จากคลัง"
Private Const SCREEN_ID = "EMSS704"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 13

Private Const CONST_SEQUENCE = 0
Private Const CONST_QUANTITY = 1
Private Const CONST_UNIT_SHORT_NAME = 2
Private Const CONST_MAKE_CODE = 3
Private Const CONST_PART_CODE = 4
Private Const CONST_PART_NAME = 5
Private Const CONST_PRICE = 6
Private Const CONST_PART_ID = 7
Private Const CONST_MAKE_ID = 8
Private Const CONST_TRANS_ID = 9
Private Const CONST_UNIT_ID = 10
Private Const CONST_UNIT_CODE = 11
Private Const CONST_MAKE_NAME = 12

Private Const CS_TRANS_ID = 0
Private Const CS_PART_ID = 1
Private Const CS_PART_CODE = 2
Private Const CS_PART_NAME = 3
Private Const CS_MAKE_ID = 4
Private Const CS_MAKE_CODE = 5
Private Const CS_MAKE_NAME = 6
Private Const CS_UNIT_ID = 7
Private Const CS_UNIT_CODE = 8
Private Const CS_UNIT_SHORT_NAME = 9
Private Const CS_QUANTITY = 10
Private Const CS_PRICE = 11
Private Const CS_TRANS_ORDER_N = 12

Private Const CONST_TRANS_TYPE_PART = "P"
Private Const CONST_TRANS_TYPE_DISPOSAL = "D"

Private Const CONST_SERVICE_OPTION_FROM = "F"
Private Const CONST_SERVICE_OPTION_TO = "T"

Private Const CONST_TRANS_DOC_STATUS_OPEN = "O"
Private Const CONST_TRANS_DOC_STATUS_NO = "N"
Private Const CONST_TRANS_DOC_STATUS_YES = "Y"
Private Const CONST_TRANS_DOC_STATUS_DESC_OPEN = "จัดทำเอกสาร"
Private Const CONST_TRANS_DOC_STATUS_DESC_NO = "ยืนยันการโอน"
Private Const CONST_TRANS_DOC_STATUS_DESC_YES = "ตรวจรับแล้ว"

Private Const CONST_FROM_ORG = 1
Private Const CONST_TO_ORG = 2

Private mMainMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode

Private Const MSKDATE_INDEX_AUDIT_NAME = 2
Private Const MSKDATE_INDEX_ACCNAME = 3
Private Const MSKDATE_INDEX_SENDER_NAME = 4
Private Const MSKDATE_INDEX_APPR_NAME = 5
Private Const MSKDATE_INDEX_HEADOFF_NAME = 6
Private Const MSKDATE_INDEX_STORE_NAME = 7
Private Const MSKDATE_INDEX_HEADSTORE_NAME = 8

Private mDocNo As String
Private mMakeID As String
Private mPartID As String
Private mFlagProcessByUser As Boolean
Private mFlagMakeCodeOK As Boolean
Private mFlagPartCodeOK As Boolean
Private mTransID As String
Private mFromOrgID As String
Private mToOrgID As String
Private mDocSTATUS As String
Private mFlagUpdateDocStatus As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = FORM_TITLE
   Call Refresh_Tab_Control(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Me.tag = SCREEN_ID & "-" & gCurrBudgetType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdUpdateStatus(0).tag = "APPROVE"
   cmdUpdateStatus(1).tag = "CANCEL-APPROVE"
   Call InitForm_Style(Me)
   
   Call InitGrid
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty

   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS704 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectSearch
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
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
   
   Call ClearMainData
   
   mMainMode = Add
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mMainMode = Edit
   mSubMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ใบโอนย้ายอะไหล่จากคลัง"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteTransOrg Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectSearch
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim mReport As clsRptEMSF701
   Dim mVSP As SVSP
   
   Set mReport = New clsRptEMSF701
   mReport.C_DOC_NO = Trim$(txtDocNo.Text)
   mReport.C_FORM_NUMBER = "EMSS704"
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

Private Sub cmdUpdateStatus_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case mDocSTATUS
      Case CONST_TRANS_DOC_STATUS_OPEN    'Approve
      
         mFlagUpdateDocStatus = True
         mMainMode = Edit
         mSubMode = Initial
         Call SetMode(Me, mMainMode)
         Call SetLocalMode
         
         Me.Enabled = True
         If mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
         
      Case CONST_TRANS_DOC_STATUS_NO         ' CancelApprove
         If MsgBox(GetMsg(Confirmation, "ยกเลิกการโอน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CancelTransOrg Then
            GoTo BEFORE_EXIT
         End If
         
        If Not GetTransOrg Then
         GoTo BEFORE_EXIT
        End If
        
        mMainMode = Ready
        mSubMode = Initial
        Call SetMode(Me, mMainMode)
        Call SetLocalMode
         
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateMainData(mFlagUpdateDocStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mFlagUpdateDocStatus Then
      If mMainMode = Add Then
         If Not InsertTransOrg Then
            GoTo BEFORE_EXIT
         End If
      ElseIf mMainMode = Edit Then
         If Not UpdateTransOrg Then
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Not ApproveTransOrg Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not GetTransOrg Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mMainMode = Add Then
      Call ClearMainData
      mMainMode = Initial
   ElseIf mMainMode = Edit Then
      Call ClearMainData("DOC_NO")
      If Not GetTransOrg Then
         GoTo BEFORE_EXIT
      End If
      mMainMode = Ready
   End If
   
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdAddItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   
   mSubMode = Add
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim CurRow As Integer
   
   If Not ValidateSubData(True) Then
      GoTo BEFORE_EXIT
   End If
   
   CurRow = grdData.row
   
   mCArray(CurRow, CONST_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   mCArray(CurRow, CONST_UNIT_SHORT_NAME) = Trim$(txtUnit.Text)
   mCArray(CurRow, CONST_MAKE_CODE) = Trim$(txtMakeCode.Text)
   mCArray(CurRow, CONST_MAKE_NAME) = Trim$(txtMakeName.Text)
   mCArray(CurRow, CONST_PART_CODE) = txtPartCode.Text
   mCArray(CurRow, CONST_PART_NAME) = Trim$(txtPartName.Text)
   mCArray(CurRow, CONST_PART_ID) = Trim$(mPartID)
   mCArray(CurRow, CONST_MAKE_ID) = Trim$(mMakeID)
   
   mCGridEx.RefreshRowIndex (CurRow)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   
   If MsgBox(GetMsg(Delete_Data_Confirm, " รายละเอียดการโอนย้ายอะไหล่ "), vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Remove (grdData.row)
   
   If mCArray.ItemCount = 0 Then
      Call ClearSubData
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.data(i, CONST_SEQUENCE) = i
      Next i
   End If
   
   mCGridEx.Rebind
   
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim pData(CONST_COL_COUNT) As String
   
   If Not ValidateSubData Then
      GoTo BEFORE_EXIT
   End If
   
   pData(CONST_SEQUENCE) = mCArray.ItemCount + 1
   pData(CONST_QUANTITY) = Format_Number(txtQuantity.Text, 0)
   pData(CONST_UNIT_SHORT_NAME) = Trim$(txtUnit.Text)
   pData(CONST_MAKE_CODE) = Trim$(txtMakeCode.Text)
   pData(CONST_MAKE_NAME) = Trim$(txtMakeName.Text)
   pData(CONST_PART_CODE) = txtPartCode.Text
   pData(CONST_PART_NAME) = Trim$(txtPartName.Text)
   pData(CONST_PART_ID) = Trim$(mPartID)
   pData(CONST_MAKE_ID) = Trim$(mMakeID)
   
   
   mCArray.Add (pData)
   mCGridEx.Rebind
   
   Call ClearSubData
   Me.Enabled = True
   If txtMakeCode.Enabled Then
      txtMakeCode.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelItem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearSubData
   mCGridEx.Rebind
   
   If mCArray.ItemCount > 0 Then
      grdData.row = mCArray.ItemCount
   End If
   
   mSubMode = Ready
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelItem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
   If mskDate(Index).Enabled Then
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS815
   
   Set frm = New frmEMSS815
   frm.show vbModal
   
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   
   mToOrgID = frm.gORG_ID
   mskToOrgCode.Text = Format_Org(frm.gORG_CODE & frm.gORG_SUBCODE)
   txtToOrgName.Text = frm.gOrg_Name
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMake_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS851
   Dim mCollect As clsMake
   
   Set frm = New frmEMSS851
   frm.show vbModal, Me
    
   If Not frm.gConfirm Then
     GoTo BEFORE_EXIT
   End If
    
   Set mCollect = frm.gClsMake
   mMakeID = mCollect.MakeID
   txtMakeCode.Text = mCollect.MakeCode
   txtMakeName.Text = mCollect.MakeName
   
   mFlagMakeCodeOK = True
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPart_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS831
   Dim mCollect As clsPart
   
   Set frm = New frmEMSS831
   Set mCollect = New clsPart
   
   frm.gMakeCode = Trim$(txtMakeCode.Text)
   
   frm.show vbModal
   
   If Not frm.gConfirm Then
      GoTo BEFORE_EXIT
   End If
    
   Set mCollect = frm.gClsPart
   txtMakeCode.Text = mCollect.MakeCode
   txtMakeName.Text = mCollect.MakeName
   txtPartCode.Text = mCollect.PartCode
   txtPartName.Text = mCollect.PartName
   txtUnit.Text = mCollect.UnitName
   
   mMakeID = mCollect.MakeID
   mPartID = mCollect.PartID
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPart_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      Call ClearSubData
      GoTo BEFORE_EXIT
   End If
   
   txtMakeCode.Text = mCArray(grdData.row, CONST_MAKE_CODE)
   txtMakeName.Text = mCArray(grdData.row, CONST_MAKE_NAME)
   mMakeID = mCArray(grdData.row, CONST_MAKE_ID)
   txtPartCode.Text = mCArray(grdData.row, CONST_PART_CODE)
   txtPartName.Text = mCArray(grdData.row, CONST_PART_NAME)
   mPartID = mCArray(grdData.row, CONST_PART_ID)
   txtQuantity.Text = Format_Number(mCArray(grdData.row, CONST_QUANTITY), 0, True)
   txtUnit.Text = mCArray(grdData.row, CONST_UNIT_SHORT_NAME)
   
   mFlagMakeCodeOK = True
   mFlagPartCodeOK = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
Dim i As Long

   If Index = 1 Then
      If Not Validate_Date(mskDate(Index).Text, True, , , False) Then
         txtPeriod.Text = ""
         txtBudgetYear.Text = ""
         GoTo BEFORE_EXIT
      End If
      
      txtPeriod.Text = GetPeriod(mskDate(Index).Text)
      txtBudgetYear.Text = GetBudgetYear(mskDate(Index).Text)
   ElseIf Index = 2 Then
      If Not Validate_Date(mskDate(Index).Text, , , , False, False) Then
         GoTo BEFORE_EXIT
      Else
         For i = MSKDATE_INDEX_ACCNAME To MSKDATE_INDEX_HEADSTORE_NAME
            Select Case i
               Case MSKDATE_INDEX_ACCNAME
                  If cboAccName.Text = "" Then GoTo NEXT_I
               Case MSKDATE_INDEX_APPR_NAME
                  If cboApprName.Text = "" Then GoTo NEXT_I
               Case MSKDATE_INDEX_AUDIT_NAME
                  If cboAuditName.Text = "" Then GoTo NEXT_I
               Case MSKDATE_INDEX_HEADOFF_NAME
                  If cboHeadOffName.Text = "" Then GoTo NEXT_I
               Case MSKDATE_INDEX_HEADSTORE_NAME
                  If cboHeadStoreName.Text = "" Then GoTo NEXT_I
               Case MSKDATE_INDEX_SENDER_NAME
                  If cboSenderName.Text = "" Then GoTo NEXT_I
               Case MSKDATE_INDEX_STORE_NAME
                  If cboStoreName.Text = "" Then GoTo NEXT_I
            End Select
         
            If mskDate(i).Text = gConstMskDate Then
               mskDate(i).Text = mskDate(Index).Text
            End If
NEXT_I:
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

Private Sub mskToOrgCode_Change()
On Error GoTo ErrHandle
   
   mToOrgID = ""
   txtToOrgName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskToOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskToOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskToOrgCode, True, "ถึงหน่วยงาน") Then
      Me.Enabled = True
      If mskToOrgCode.Enabled Then
         mskToOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not getOrg(CONST_TO_ORG) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskToOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearMainData("DOC_NO")
   
   mMainMode = Initial
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or (mMainMode <> Initial And mMainMode <> Ready) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtDocNo.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ใบโอนย้ายเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
   End If
   
   mDocNo = Trim$(txtDocNo.Text)
   If Not GetTransOrg Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   
   If Not mFlagProcessByUser Or Not mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = ""
   txtMakeName.Text = ""
   mPartID = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   
   mFlagMakeCodeOK = False
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or mFlagMakeCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMake Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle
   
   If Not mFlagProcessByUser Or Not mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = ""
   txtPartName.Text = ""
   txtUnit.Text = ""
   
   mFlagPartCodeOK = False

BEFORE_EXIT:
   mFlagProcessByUser = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mFlagProcessByUser = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Or mFlagPartCodeOK Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetPart(True) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_KeyPress")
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SelectSearch()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS715
   
   Set frm = New frmEMSS715
   frm.TranType = "P"
   Load frm
   frm.ServiceOption = CONST_SERVICE_OPTION_FROM
   frm.show vbModal
   
   If Not frm.Selected Then
      GoTo BEFORE_EXIT
   End If
   
   txtDocNo.Text = frm.TranNo
   mDocNo = Trim$(txtDocNo.Text)
   
   If Not GetTransOrg Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   mSubMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectSearch")
   Err.Raise gErrhandler.LastErrNo, "SelectSearch", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtDocNo.TabIndex = Index
   Index = Index + 1
   cmdDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   mskToOrgCode.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
   Index = Index + 1
   SmartTab.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtMakeCode.TabIndex = Index
   Index = Index + 1
   cmdMake.TabIndex = Index
   Index = Index + 1
   txtPartCode.TabIndex = Index
   Index = Index + 1
   txtPartName.TabIndex = Index
   Index = Index + 1
   txtQuantity.TabIndex = Index
   Index = Index + 1
   cmdAddItem.TabIndex = Index
   Index = Index + 1
   cmdEditItem.TabIndex = Index
   Index = Index + 1
   cmdDeleteItem.TabIndex = Index
   Index = Index + 1
   cmdSaveItem.TabIndex = Index
   Index = Index + 1
   cmdCancelItem.TabIndex = Index
   Index = Index + 1
   cboAuditName.TabIndex = Index
   Index = Index + 1
   txtAuditPosition.TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   cboAccName.TabIndex = Index
   Index = Index + 1
   txtAccPosition.TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   cboSenderName.TabIndex = Index
   Index = Index + 1
   txtSenderPosition.TabIndex = Index
   Index = Index + 1
   mskDate(4).TabIndex = Index
   Index = Index + 1
   cmdDate(4).TabIndex = Index
   Index = Index + 1
   cboApprName.TabIndex = Index
   Index = Index + 1
   txtApprPosition.TabIndex = Index
   Index = Index + 1
   mskDate(5).TabIndex = Index
   Index = Index + 1
   cboHeadOffName.TabIndex = Index
   Index = Index + 1
   txtHeadOffPosition.TabIndex = Index
   Index = Index + 1
   mskDate(6).TabIndex = Index
   Index = Index + 1
   cmdDate(6).TabIndex = Index
   Index = Index + 1
   cboStoreName.TabIndex = Index
   Index = Index + 1
   txtStorePosition.TabIndex = Index
   Index = Index + 1
   mskDate(7).TabIndex = Index
   Index = Index + 1
   cmdDate(7).TabIndex = Index
   Index = Index + 1
   cboHeadStoreName.TabIndex = Index
   Index = Index + 1
   txtHeadStorePosition.TabIndex = Index
   Index = Index + 1
   mskDate(8).TabIndex = Index
   Index = Index + 1
   cmdDate(8).TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDocNo.maxLength = 20
   txtRemark.maxLength = 250
   txtMakeCode.maxLength = 5
   txtPartCode.maxLength = 20
   txtQuantity.alignment = vbRightJustify
   txtQuantity.InputStyle = eNumberHasComma
   txtQuantity.MaxValue = 999999
   txtAuditPosition.maxLength = 100
   txtAccPosition.maxLength = 100
   txtSenderPosition.maxLength = 100
   txtApprPosition.maxLength = 100
   txtHeadOffPosition.maxLength = 100
   txtStorePosition.maxLength = 100
   txtHeadStorePosition.maxLength = 100
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i

   SmartTab.AddMenu ("รายละเอียดการโอนย้ายอะไหล่")
   SmartTab.AddMenu ("ลงชื่อส่งมอบ")
   SmartTab.AddMenu ("ลงชื่อตรวจรับ")
   SmartTab.ShowMenu
   SmartTab.Selected(0) = True
   
   fraTab(0).BackColor = COLOR_TAB_PANEL
   fraTab(1).BackColor = COLOR_TAB_PANEL
   fraTab(2).BackColor = COLOR_TAB_PANEL
   
   If Not getOrg(CONST_FROM_ORG) Then
      GoTo BEFORE_EXIT
   End If
   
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

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TRANS_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_NAME", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   'MainMode
   Select Case mMainMode
      Case Initial   'Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         lblTransDate.ForeColor = CONST_TEXT_BLACK
         lblToOrg.ForeColor = CONST_TEXT_BLUE
      
      Case Ready  'Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               obj.Enabled = False
            End If
            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next
         
         txtDocNo.Enabled = True
         cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
         
         mFlagUpdateDocStatus = False
         
         Select Case mDocSTATUS
            Case CONST_TRANS_DOC_STATUS_OPEN
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
               
               cmdUpdateStatus(0).Visible = True
               cmdUpdateStatus(1).Visible = False
               cmdUpdateStatus(0).Enabled = cBoolTag(cmdUpdateStatus(0).tag)

            Case CONST_TRANS_DOC_STATUS_NO
               cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
               cmdDelete.Enabled = False
               
               cmdUpdateStatus(0).Visible = False
               cmdUpdateStatus(1).Visible = True
               cmdUpdateStatus(1).Enabled = cBoolTag(cmdUpdateStatus(1).tag)

            Case CONST_TRANS_DOC_STATUS_YES
               cmdEdit.Enabled = False
               cmdDelete.Enabled = False
               
               cmdUpdateStatus(0).Visible = True
               cmdUpdateStatus(1).Visible = False
               cmdUpdateStatus(0).Enabled = False

         End Select
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         lblTransDate.ForeColor = CONST_TEXT_BLACK
         lblToOrg.ForeColor = CONST_TEXT_BLUE
      
      Case Add       'Add
         cmdDocNo.Enabled = False
         mskDate(0).Enabled = True
         cmdDate(0).Enabled = True
         mskToOrgCode.Enabled = True
         cmdOrg.Enabled = True
         txtRemark.Enabled = True
         
         cboAuditName.Enabled = True
         txtAuditPosition.Enabled = True
         mskDate(2).Enabled = True
         cmdDate(2).Enabled = True
         cboAccName.Enabled = True
         txtAccPosition.Enabled = True
         mskDate(3).Enabled = True
         cmdDate(3).Enabled = True
         cboSenderName.Enabled = True
         txtSenderPosition.Enabled = True
         mskDate(4).Enabled = True
         cmdDate(4).Enabled = True
         cboApprName.Enabled = True
         txtApprPosition.Enabled = True
         mskDate(5).Enabled = True
         cmdDate(5).Enabled = True
         cboHeadOffName.Enabled = True
         txtHeadOffPosition.Enabled = True
         mskDate(6).Enabled = True
         cmdDate(6).Enabled = True
         cboStoreName.Enabled = True
         txtStorePosition.Enabled = True
         mskDate(7).Enabled = True
         cmdDate(7).Enabled = True
         cboHeadStoreName.Enabled = True
         txtHeadStorePosition.Enabled = True
         mskDate(8).Enabled = True
         cmdDate(8).Enabled = True
         
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDocDate.ForeColor = CONST_TEXT_BLUE
         lblTransDate.ForeColor = CONST_TEXT_BLACK
         lblToOrg.ForeColor = CONST_TEXT_BLUE
         
      Case Edit         'Edit
         Dim blnEnabled As Boolean
         
         If Not mFlagUpdateDocStatus Then
            cmdEdit.Visible = True
            
            Select Case mDocSTATUS
               Case CONST_TRANS_DOC_STATUS_OPEN
                  blnEnabled = True
               Case CONST_TRANS_DOC_STATUS_NO
                  blnEnabled = True
                  mSubMode = Initial
               Case CONST_TRANS_DOC_STATUS_YES
                  blnEnabled = False
                  mSubMode = Initial
            End Select
            
            lblDocNo.ForeColor = CONST_TEXT_RED
            lblDocDate.ForeColor = CONST_TEXT_BLUE
            lblTransDate.ForeColor = CONST_TEXT_BLACK
            lblToOrg.ForeColor = CONST_TEXT_BLUE
         Else
            cmdEdit.Visible = False
            blnEnabled = False
            mSubMode = Initial
            
            lblDocNo.ForeColor = CONST_TEXT_BLACK
            lblDocDate.ForeColor = CONST_TEXT_BLACK
            lblTransDate.ForeColor = CONST_TEXT_BLUE
            lblToOrg.ForeColor = CONST_TEXT_BLACK
         End If
         
         txtDocNo.Enabled = blnEnabled
         cmdDocNo.Enabled = False
         mskDate(0).Enabled = blnEnabled
         cmdDate(0).Enabled = blnEnabled
         mskDate(1).Enabled = Not blnEnabled
         cmdDate(1).Enabled = Not blnEnabled
         mskToOrgCode.Enabled = blnEnabled
         cmdOrg.Enabled = blnEnabled
         txtRemark.Enabled = blnEnabled
         
         cboAuditName.Enabled = blnEnabled
         txtAuditPosition.Enabled = blnEnabled
         mskDate(2).Enabled = blnEnabled
         cmdDate(2).Enabled = blnEnabled
         cboAccName.Enabled = blnEnabled
         txtAccPosition.Enabled = blnEnabled
         mskDate(3).Enabled = blnEnabled
         cmdDate(3).Enabled = blnEnabled
         cboSenderName.Enabled = blnEnabled
         txtSenderPosition.Enabled = blnEnabled
         mskDate(4).Enabled = blnEnabled
         cmdDate(4).Enabled = blnEnabled
         cboApprName.Enabled = blnEnabled
         txtApprPosition.Enabled = blnEnabled
         mskDate(5).Enabled = blnEnabled
         cmdDate(5).Enabled = blnEnabled
         cboHeadOffName.Enabled = blnEnabled
         txtHeadOffPosition.Enabled = blnEnabled
         mskDate(6).Enabled = blnEnabled
         cmdDate(6).Enabled = blnEnabled
         cboStoreName.Enabled = blnEnabled
         txtStorePosition.Enabled = blnEnabled
         mskDate(7).Enabled = blnEnabled
         cmdDate(7).Enabled = blnEnabled
         cboHeadStoreName.Enabled = blnEnabled
         txtHeadStorePosition.Enabled = blnEnabled
         mskDate(8).Enabled = blnEnabled
         cmdDate(8).Enabled = blnEnabled
         
         cmdUpdateStatus(0).Visible = False
         cmdUpdateStatus(1).Visible = False
         
   End Select
   
   'SubMode
   Select Case mSubMode
      Case Initial      'Initial
         grdData.Enabled = True
         
         txtMakeCode.Enabled = False
         cmdMake.Enabled = False
         txtPartCode.Enabled = False
         cmdPart.Enabled = False
         txtQuantity.Enabled = False
         
         cmdAddItem.Visible = False
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
      Case Ready  'Ready
         grdData.Enabled = True
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = True
         cmdDeleteItem.Visible = True
         cmdSaveItem.Visible = False
         cmdCancelItem.Visible = False
         
         If mCArray.ItemCount > 0 Then
            txtMakeCode.Enabled = True
            cmdMake.Enabled = True
            txtPartCode.Enabled = True
            cmdPart.Enabled = True
            txtQuantity.Enabled = True
            
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = True
            cmdDeleteItem.Enabled = True
         Else
            txtMakeCode.Enabled = False
            cmdMake.Enabled = False
            txtPartCode.Enabled = False
            cmdPart.Enabled = False
            txtQuantity.Enabled = False
            
            cmdAddItem.Enabled = True
            cmdEditItem.Enabled = False
            cmdDeleteItem.Enabled = False
         End If
      
      Case Add       'Add
         grdData.Enabled = False
         
         txtMakeCode.Enabled = True
         cmdMake.Enabled = True
         txtPartCode.Enabled = True
         cmdPart.Enabled = True
         txtQuantity.Enabled = True
         
         cmdAddItem.Visible = True
         cmdEditItem.Visible = False
         cmdDeleteItem.Visible = False
         cmdSaveItem.Visible = True
         cmdCancelItem.Visible = True
         cmdAddItem.Enabled = False
         cmdSaveItem.Enabled = True
         cmdCancelItem.Enabled = True
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearMainData(Optional clearOption As String = "")
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtFromOrg" And ((clearOption = "DOC_NO" And obj.name <> "txtDocNo") Or clearOption = "") Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = mskToOrgCode.name Then
            obj.Text = gConstOrgFormat
         Else
            obj.Text = gConstMskDate
         End If
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   
   mTransID = ""
   lblStatus.Caption = "สถานะ - "
   
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMainData")
   Err.Raise gErrhandler.LastErrNo, "ClearMainData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubData()
On Error GoTo ErrHandle

   mMakeID = ""
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   mPartID = ""
   txtPartCode.Text = ""
   txtPartName.Text = ""
   txtQuantity.Text = ""
   txtUnit.Text = ""
   
   mFlagMakeCodeOK = False
   mFlagPartCodeOK = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubData")
   Err.Raise gErrhandler.LastErrNo, "ClearSubData", gErrhandler.LastErrMsg
End Sub

Private Function GetMake() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   
   Dim strServiceName As String

   GetMake = False
   
   strServiceName = "E6_GetMake"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Len(Trim$(txtMakeCode.Text)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", Trim$(txtMakeCode.Text)) Then GoTo BEFORE_EXIT
   Else
      MsgBox GetMsg(Missing_Data, "ยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "ยี่ห้อ") Then
      GoTo BEFORE_EXIT
   End If
   
   mMakeID = SASDGetValue_Array(gSASc, lngSout, "MAKE_ID", 0)
   txtMakeName.Text = SASDGetValue_Array(gSASc, lngSout, "MAKE_NAME", 0)
   
   mFlagMakeCodeOK = True
   
   GetMake = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMake")
   Err.Raise gErrhandler.LastErrNo, "GetMake", gErrhandler.LastErrMsg
End Function

Private Function GetPart(Optional ByVal PartStatusCheck As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   GetPart = False
   
   strServiceName = "E8_GetPart"
   
   If Len(mMakeID) = 0 Or mMakeID = "0" Then
      If Len(txtMakeCode.Text) > 0 Then
         If Not GetMake Then
            GoTo BEFORE_EXIT
         End If
      Else
         MsgBox GetMsg(Missing_Data, "รหัสยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
        If txtMakeCode.Enabled Then
            txtMakeCode.SetFocus
        End If
        GoTo BEFORE_EXIT:
      End If
   End If
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If (PartStatusCheck) Then ' Y -> if Part_Status == 'N' แจ้ง Error ว่า หมายเลขพัสดุมีสถานะเป็นยกเลิก
      If Not SASDAddVar(gSASc, lngSin, "PART_STATUS_CHECK", "Y") Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "MAKE_ID", mMakeID) Then GoTo BEFORE_EXIT
   If Trim$(mPartID) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_ID", Trim$(mPartID)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPartCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", "2548") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "หมายเลขพัสดุ") Then
      GoTo BEFORE_EXIT
   End If
   
   mPartID = SASDGetValue(gSASc, lngSout, "PART_ID")
   txtPartCode.Text = SASDGetValue(gSASc, lngSout, "PART_CODE")
   txtPartName.Text = SASDGetValue(gSASc, lngSout, "PART_NAME")
   txtUnit.Text = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   
   mFlagPartCodeOK = True
   
   GetPart = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart")
   Err.Raise gErrhandler.LastErrNo, "GetPart", gErrhandler.LastErrMsg
End Function

Private Function ValidateMainData(Optional ByVal isRequireTransDate As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   Dim cls As clsValidateCboOfficer
   
   ValidateMainData = False
   
   If GetLenght(txtDocNo.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "ใบโอนย้ายเลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(0), "วันที่เอกสาร") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateMaskedDate(mskDate(1), "วันที่โอน", isRequireTransDate) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Org(mskToOrgCode, True, "ถึงหน่วยงาน") Then
      Me.Enabled = True
      If mskToOrgCode.Enabled Then
         mskToOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If GetLenght(mToOrgID) = 0 Then
      If Not getOrg(CONST_TO_ORG) Then
         Me.Enabled = True
         If mskToOrgCode.Enabled Then
            mskToOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mCArray.ItemCount = 0 Then
      MsgBox GetMsg(Missing_Data, "รายละเอียดการโอนย้ายอะไหล่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      SmartTab.Selected(0) = True
      If cmdAddItem.Enabled Then
         cmdAddItem.SetFocus
      End If
      GoTo BEFORE_EXIT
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
   
   If Not ValidateMaskedDate(mskDate(2), "วันที่ลงชื่อผู้ตรวจทาน", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate And mskDate(2).Text <> gConstMskDate Then
      If DateCompare(mskDate(1), mskDate(2)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้ตรวจทาน", "วันที่ลงชื่อผู้ตรวจทานต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(2).Enabled And mskDate(2).Visible Then
            mskDate(2).SetFocus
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
   
   If Not ValidateMaskedDate(mskDate(3), "วันที่ลงชื่อผู้ลงบัญชีจ่าย", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate And mskDate(3).Text <> gConstMskDate Then
      If DateCompare(mskDate(1), mskDate(3)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้ลงบัญชีจ่าย", "วันที่ลงชื่อผู้ลงบัญชีจ่ายต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(3).Enabled And mskDate(3).Visible Then
            mskDate(3).SetFocus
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
   
   If Not ValidateMaskedDate(mskDate(4), "วันที่ลงชื่อผู้ส่งมอบ", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate And mskDate(4).Text <> gConstMskDate Then
      If DateCompare(mskDate(1), mskDate(4)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้ส่งมอบ", "วันที่ลงชื่อผู้ส่งมอบต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(4).Enabled And mskDate(4).Visible Then
            mskDate(4).SetFocus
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
   
   If Not ValidateMaskedDate(mskDate(5), "วันที่ลงชื่อผู้อนุมัติ", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate And mskDate(5).Text <> gConstMskDate Then
      If DateCompare(mskDate(1), mskDate(5)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อผู้อนุมัติ", "วันที่ลงชื่อผู้อนุมัติต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(5).Enabled And mskDate(5).Visible Then
            mskDate(5).SetFocus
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
   
   If Not ValidateMaskedDate(mskDate(6), "วันที่ลงชื่อหัวหน้าหน่วยงาน", False, 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate And mskDate(6).Text <> gConstMskDate Then
      If DateCompare(mskDate(1), mskDate(6)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อหัวหน้าหน่วยงาน", "วันที่ลงชื่อหัวหน้าหน่วยงานต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(1) = True
         If mskDate(6).Enabled And mskDate(6).Visible Then
            mskDate(6).SetFocus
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
   
   If Not ValidateMaskedDate(mskDate(7), "วันที่ลงชื่อเจ้าหน้าที่พัสดุ", False, 2) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate And mskDate(7).Text <> gConstMskDate Then
      If DateCompare(mskDate(1), mskDate(7)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อเจ้าหน้าที่พัสดุ", "วันที่ลงชื่อเจ้าหน้าที่พัสดุต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If mskDate(7).Enabled And mskDate(7).Visible Then
            mskDate(7).SetFocus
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
   
   If Not ValidateMaskedDate(mskDate(8), "วันที่ลงชื่อหัวหน้าพัสดุ", False, 2) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate And mskDate(8).Text <> gConstMskDate Then
      If DateCompare(mskDate(1), mskDate(8)) < 0 Then
         MsgBox GetMsg(No_Data_Match, "วันที่ลงชื่อหัวหน้าพัสดุ", "วันที่ลงชื่อหัวหน้าพัสดุต้องไม่น้อยกว่าวันที่โอน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         SmartTab.Selected(2) = True
         If mskDate(8).Enabled And mskDate(8).Visible Then
            mskDate(8).SetFocus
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
   
   ValidateMainData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMainData")
   Err.Raise gErrhandler.LastErrNo, "ValidateMainData", gErrhandler.LastErrMsg
End Function

Private Function ValidateSubData(Optional ByVal isEditItem As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   ValidateSubData = False
   
   If Len(Trim$(mMakeID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ยี่ห้อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMakeCode.Enabled Then
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(mPartID)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtPartCode.Enabled Then
         txtPartCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtQuantity.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtQuantity.Enabled Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf CDbl(Format_Number(txtQuantity.Text, 0, False)) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "จำนวน", " จำนวนต้องมากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtQuantity.Enabled Then
         txtQuantity.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   Dim i As Integer
   For i = 1 To mCArray.ItemCount
      If isEditItem And i = grdData.row Then
      
      Else
         If mPartID = mCArray(i, CONST_PART_ID) Then
            MsgBox GetMsg(Duplicate_Data, "หมายเลขพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.Enabled = True
            If txtPartCode.Enabled Then
               txtPartCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
         
   ValidateSubData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubData")
   Err.Raise gErrhandler.LastErrNo, "ValidateSubData", gErrhandler.LastErrMsg
End Function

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

Private Function getOrg(sOption As Integer) As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim mOrgCode As String
   Dim mOrgSubCode As String
   
   getOrg = False
   
   strServiceName = "E1_GetOrg"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If sOption = CONST_FROM_ORG Then
      mOrgCode = gUser.Org_Code
      mOrgSubCode = gUser.Org_SubCode
   ElseIf sOption = CONST_TO_ORG Then
      mOrgCode = Left$(mskToOrgCode.Text, 3)
      mOrgSubCode = Right$(mskToOrgCode.Text, 2)
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_INT_TYPE", "I") Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE", mOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_SUBCODE", mOrgSubCode) Then
      GoTo BEFORE_EXIT
   End If


   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   If sOption = CONST_FROM_ORG Then
      txtFromOrg.Text = mOrgCode & "-" & mOrgSubCode & " " & SASDGetValue(gSASc, lngSout, "ORG_NAME")
   ElseIf sOption = CONST_TO_ORG Then
      mToOrgID = SASDGetValue(gSASc, lngSout, "ORG_ID")
      txtToOrgName.Text = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   End If
   
   getOrg = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   Err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function

Private Function GetTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim j As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strTmp As String
   
   Dim pData() As String
   Dim pDataCS() As String
   Dim cls As clsPipeData
   
   GetTransOrg = False
   
   strServiceName = "E7_GetTransOrg"
   
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", mDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPTION_FROM) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_TYPE", CONST_TRANS_TYPE_PART) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then
      Me.Enabled = True
      If txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mTransID = SASDGetValue(gSASc, lngSout, "TRANS_ID")
   txtDocNo.Text = SASDGetValue(gSASc, lngSout, "DOC_NO")
   mskDate(0).Text = ThaiDate(SASDGetValue(gSASc, lngSout, "DOC_DATE"))
   
   strTmp = SASDGetValue(gSASc, lngSout, "TRANS_DATE")
   mskDate(1).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   If mskDate(1).Text <> gConstMskDate Then
      txtBudgetYear.Text = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
      txtPeriod.Text = SASDGetValue(gSASc, lngSout, "PAYMENT_PERIOD")
   End If
   
   txtRemark.Text = SASDGetValue(gSASc, lngSout, "REMARK")
   
   txtCreateUser.Text = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   txtCreateDateTime.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   txtUpdateDateTime.Text = UserDateToThai(SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME"))
   
   mDocSTATUS = SASDGetValue(gSASc, lngSout, "FLAG_REC")
   lblStatus.Caption = "สถานะ - " & DecodeDocStatus(mDocSTATUS)
   
   cboAuditName.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_NAME")
   txtAuditPosition.Text = SASDGetValue(gSASc, lngSout, "P126_AUDIT_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_AUDIT_DATE")
   mskDate(2).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboAccName.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_NAME")
   txtAccPosition.Text = SASDGetValue(gSASc, lngSout, "P126_ACC_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_ACC_DATE")
   mskDate(3).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboSenderName.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_NAME")
   txtSenderPosition.Text = SASDGetValue(gSASc, lngSout, "P126_SENDER_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_SENDER_DATE")
   mskDate(4).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboApprName.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_NAME")
   txtApprPosition.Text = SASDGetValue(gSASc, lngSout, "P126_APPR_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_APPR_DATE")
   mskDate(5).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadOffName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_NAME")
   txtHeadOffPosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_OFF_DATE")
   mskDate(6).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_NAME")
   txtStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_STORE_DATE")
   mskDate(7).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   cboHeadStoreName.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_NAME")
   txtHeadStorePosition.Text = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_POS")
   strTmp = SASDGetValue(gSASc, lngSout, "P126_HEAD_STORE_DATE")
   mskDate(8).Text = IIf(strTmp <> "", ThaiDate(strTmp), gConstMskDate)
   
   txtFromOrg.Text = SASDGetValue(gSASc, lngSout, "FROM_ORG_CODE") & " " & SASDGetValue(gSASc, lngSout, "FROM_ORG_NAME")
   mFromOrgID = SASDGetValue(gSASc, lngSout, "FROM_ORG_ID")
   mskToOrgCode.Text = SASDGetValue(gSASc, lngSout, "TO_ORG_CODE")
   txtToOrgName.Text = SASDGetValue(gSASc, lngSout, "TO_ORG_NAME")
   mToOrgID = SASDGetValue(gSASc, lngSout, "TO_ORG_ID")
   
   'Data Detail
   lngRowCount = val(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSASc, lngSout, "COL_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   ReDim pDataCS(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, RowPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         Call .SetValue(i, "RECORD")
         For j = 0 To CONST_COL_COUNT - 1
            Select Case j
               Case CS_TRANS_ORDER_N: pDataCS(j) = .GetValue(i)
               Case CS_QUANTITY: pDataCS(j) = Format_Number(.GetValue(i), 0)
               Case CS_UNIT_SHORT_NAME: pDataCS(j) = .GetValue(i)
               Case CS_MAKE_CODE: pDataCS(j) = .GetValue(i)
               Case CS_PART_CODE: pDataCS(j) = .GetValue(i)
               Case CS_PART_NAME: pDataCS(j) = .GetValue(i)
               Case CS_PRICE: pDataCS(j) = Format_Number(.GetValue(i))
               Case CS_PART_ID: pDataCS(j) = .GetValue(i)
               Case CS_MAKE_ID: pDataCS(j) = .GetValue(i)
               Case CS_TRANS_ID: pDataCS(j) = .GetValue(i)
               Case CS_UNIT_ID: pDataCS(j) = .GetValue(i)
               Case CS_UNIT_CODE: pDataCS(j) = .GetValue(i)
               Case CS_MAKE_NAME: pDataCS(j) = .GetValue(i)
            End Select
         Next j
         
         pData(CONST_SEQUENCE) = pDataCS(CS_TRANS_ORDER_N)
         pData(CONST_QUANTITY) = pDataCS(CS_QUANTITY)
         pData(CONST_UNIT_SHORT_NAME) = pDataCS(CS_UNIT_SHORT_NAME)
         pData(CONST_MAKE_CODE) = pDataCS(CS_MAKE_CODE)
         pData(CONST_PART_CODE) = pDataCS(CS_PART_CODE)
         pData(CONST_PART_NAME) = pDataCS(CS_PART_NAME)
         pData(CONST_PRICE) = pDataCS(CS_PRICE)
         pData(CONST_PART_ID) = pDataCS(CS_PART_ID)
         pData(CONST_MAKE_ID) = pDataCS(CS_MAKE_ID)
         pData(CONST_TRANS_ID) = pDataCS(CS_TRANS_ID)
         pData(CONST_UNIT_ID) = pDataCS(CS_UNIT_ID)
         pData(CONST_UNIT_CODE) = pDataCS(CS_UNIT_CODE)
         pData(CONST_MAKE_NAME) = pDataCS(CS_MAKE_NAME)
         
         mCArray.Add (pData)
      Next i
      
   End With
   
   mCGridEx.Rebind
   
   GetTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetTransOrg")
   Err.Raise gErrhandler.LastErrNo, "GetTransOrg", gErrhandler.LastErrMsg
End Function

Private Function InsertTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim pData() As String
   Dim cls As clsPipeData

   InsertTransOrg = False
   
   strServiceName = "E7_InsTransOrg"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then 'BudgetYear จาก วันที่เอกสาร
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(0).Text)) Then 'Payment Period จาก วันที่เอกสาร
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_ORG_ID", Trim$(mToOrgID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_TRANS_TYPE_PART) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(7).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(8).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   RowCount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_QUANTITY), 0, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID_COUNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = CLng(SASDGetValue(gSASc, lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_QUANTITY, "QUANTITY")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_PRICE, "PRICE")
      Call .SetValue(CONST_PART_ID, "PART_ID")
      Call .SetValue(CONST_MAKE_ID, "MAKE_ID")
      Call .SetValue(CONST_TRANS_ID, "TRANS_ID")
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      
      mCArray.Clear
      For i = 0 To lngRowCount - 1
         pData(CONST_SEQUENCE) = CStr(i + 1)
         pData(CONST_QUANTITY) = Format_Number(.GetValue(CONST_QUANTITY), 0, True)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_MAKE_CODE) = .GetValue(CONST_MAKE_CODE)
         pData(CONST_PART_CODE) = .GetValue(CONST_PART_CODE)
         pData(CONST_PART_NAME) = .GetValue(CONST_PART_NAME)
         pData(CONST_PRICE) = Format_Number(.GetValue(CONST_PRICE))
         pData(CONST_PART_ID) = .GetValue(CONST_PART_ID)
         pData(CONST_MAKE_ID) = .GetValue(CONST_MAKE_ID)
         pData(CONST_TRANS_ID) = .GetValue(CONST_TRANS_ID)
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         
         mCArray.Add (pData)
      Next i
      
      mCGridEx.Rebind
      
   End With
   
   mDocNo = Trim$(txtDocNo.Text)
   
   InsertTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertTransOrg")
   Err.Raise gErrhandler.LastErrNo, "InsertTransOrg", gErrhandler.LastErrMsg
End Function

Private Function UpdateTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long

   UpdateTransOrg = False
   
   strServiceName = "E7_UpdTransOrg"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", GetBudgetYear(mskDate(0).Text)) Then 'BudgetYear จาก วันที่เอกสาร
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(0).Text)) Then 'Payment Period จาก วันที่เอกสาร
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_NO", Trim$(txtDocNo.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TO_ORG_ID", Trim$(mToOrgID)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_NAME", Trim$(cboAuditName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_POS", Trim$(txtAuditPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_AUDIT_DATE", DateDMY2YMD(mskDate(2).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_NAME", Trim$(cboAccName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_POS", Trim$(txtAccPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_ACC_DATE", DateDMY2YMD(mskDate(3).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_NAME", Trim$(cboSenderName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_POS", Trim$(txtSenderPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_SENDER_DATE", DateDMY2YMD(mskDate(4).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_NAME", Trim$(cboStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_POS", Trim$(txtStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_STORE_DATE", DateDMY2YMD(mskDate(7).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_NAME", Trim$(cboHeadStoreName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_POS", Trim$(txtHeadStorePosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_STORE_DATE", DateDMY2YMD(mskDate(8).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_NAME", Trim$(cboApprName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_POS", Trim$(txtApprPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_APPR_DATE", DateDMY2YMD(mskDate(5).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_NAME", Trim$(cboHeadOffName.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_POS", Trim$(txtHeadOffPosition.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "P126_HEAD_OFF_DATE", DateDMY2YMD(mskDate(6).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   RowCount = 0
   For i = 1 To mCArray.ItemCount
         If Not SASDAddVar_Array(gSASc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, lngSin, "QUANTITY", Format_Number(mCArray(i, CONST_QUANTITY), 0, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "PART_ID_COUNT", Trim$(str(RowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mDocNo = Trim$(txtDocNo.Text)
   
   UpdateTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateTransOrg")
   Err.Raise gErrhandler.LastErrNo, "UpdateTransOrg", gErrhandler.LastErrMsg
End Function

Private Function DeleteTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim RowCount As Long

   DeleteTransOrg = False
   
   strServiceName = "E7_DelTransOrg"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteTransOrg")
   Err.Raise gErrhandler.LastErrNo, "DeleteTransOrg", gErrhandler.LastErrMsg
End Function

Private Function ApproveTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   ApproveTransOrg = False
   
   strServiceName = "E7_ApproveTransOrg"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "TRANS_DATE", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PAYMENT_PERIOD", GetPeriod(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg, False)

   If lngRetCode = RET_STOCK_NOT_ENOUGH Then
      Dim frm As frmEMSS752
      Set frm = New frmEMSS752
      
      Load frm
      Call frm.Init(lngSout)
      frm.show vbModal
      
      Set frm = Nothing
      GoTo BEFORE_EXIT
   ElseIf lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   ApproveTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApproveTransOrg")
   Err.Raise gErrhandler.LastErrNo, "ApproveTransOrg", gErrhandler.LastErrMsg
End Function

Private Function CancelTransOrg() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   CancelTransOrg = False
   
   strServiceName = "E7_CancelTransOrg"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "TRANS_ID", mTransID) Then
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

   Call SASDShow_Return_Update(gSASc, lngSout, lngRetCode, strRetMsg, False)

   If lngRetCode <> RET_OK Then
      GoTo BEFORE_EXIT
   End If
   
   CancelTransOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelTransOrg")
   Err.Raise gErrhandler.LastErrNo, "CancelTransOrg", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle

   Select Case Status
      Case CONST_TRANS_DOC_STATUS_OPEN
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_OPEN
      Case CONST_TRANS_DOC_STATUS_NO
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_NO
      Case CONST_TRANS_DOC_STATUS_YES
         DecodeDocStatus = CONST_TRANS_DOC_STATUS_DESC_YES
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function
