VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS308 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   76
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdChackAMT 
      Caption         =   "ตรวจสอบเงินคงเหลือ"
      Height          =   315
      Left            =   2970
      TabIndex        =   5
      Top             =   540
      Width           =   3015
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   30
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   34
      Top             =   6740
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5520
      TabIndex        =   33
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   32
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   31
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   37
      Top             =   -90
      Width           =   11715
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   150
         TabIndex        =   75
         Top             =   990
         Width           =   5895
         _ExtentX        =   10398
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
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   42
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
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
            Left            =   6240
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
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
         Begin VB.Label Label8 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   46
            Top             =   180
            Width           =   555
         End
         Begin VB.Label Label9 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   45
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label11 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   44
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label12 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   43
            Top             =   180
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   855
         Left            =   150
         TabIndex        =   39
         Top             =   240
         Width           =   11415
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2370
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   405
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   1980
            TabIndex        =   1
            Top             =   45
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1200
            TabIndex        =   3
            Top             =   405
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2400
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   45
            Width           =   3420
            _ExtentX        =   6033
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1200
            TabIndex        =   0
            Top             =   30
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ "
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   690
            TabIndex        =   41
            Top             =   450
            Width           =   450
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   435
            TabIndex        =   40
            Top             =   90
            Width           =   720
         End
      End
      Begin EMS.SmartTextBox txtSys_cash_amt 
         Height          =   315
         Left            =   2310
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtCash_amt 
         Height          =   315
         Left            =   2310
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   5160
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   705
         Left            =   2310
         TabIndex        =   23
         Top             =   5520
         Width           =   4395
         _ExtentX        =   7752
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   250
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
      Begin EMS.SmartTextBox txtSys_cheque_qty 
         Height          =   315
         Left            =   6870
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   4800
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtCheque_qty 
         Height          =   315
         Left            =   6870
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   5160
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   6
         MaxLength       =   14
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtSys_cheque_amt 
         Height          =   315
         Left            =   8730
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   4800
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtCheque_amt 
         Height          =   315
         Left            =   8730
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   5160
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtAdvance_amt 
         Height          =   315
         Left            =   8730
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   5520
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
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
      Begin EMS.SmartTextBox txtAMT 
         Height          =   315
         Left            =   8730
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   5880
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Frame FrameIndex1 
         BackColor       =   &H00E8EFE0&
         Height          =   3375
         Left            =   150
         TabIndex        =   38
         Top             =   1350
         Width           =   11415
         Begin VB.Frame Frame5 
            BackColor       =   &H00E8EFE0&
            Height          =   1005
            Left            =   120
            TabIndex        =   63
            ToolTipText     =   "0166400"
            Top             =   2260
            Width           =   11130
            Begin EMS.SmartTextBox txtCHQ_NO 
               Height          =   315
               Left            =   975
               TabIndex        =   12
               TabStop         =   0   'False
               Top             =   180
               Width           =   1110
               _ExtentX        =   1958
               _ExtentY        =   556
               Alignment       =   2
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
            Begin EMS.SmartTextBox txtDispenser_name 
               Height          =   315
               Left            =   975
               TabIndex        =   15
               TabStop         =   0   'False
               Top             =   570
               Width           =   3585
               _ExtentX        =   6324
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
            Begin EMS.SmartTextBox txtCHQ_AMT 
               Height          =   315
               Left            =   6735
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   570
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtBank_name 
               Height          =   315
               Left            =   3315
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   180
               Width           =   2895
               _ExtentX        =   5106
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
            Begin EMS.SmartTextBox txtBank_branch 
               Height          =   315
               Left            =   6735
               TabIndex        =   14
               TabStop         =   0   'False
               Top             =   180
               Width           =   2895
               _ExtentX        =   5106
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
            Begin VB.Label lblBank_branch 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "สาขา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5940
               TabIndex        =   74
               Top             =   240
               Width           =   735
            End
            Begin VB.Label lblBank_name 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "ธนาคาร"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2550
               TabIndex        =   73
               Top             =   240
               Width           =   735
            End
            Begin VB.Label lblCHQ_AMT 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "จำนวนเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   5310
               TabIndex        =   66
               Top             =   630
               Width           =   1305
            End
            Begin VB.Label lblCHQ_NO 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "เลขที่เช็ค "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   210
               TabIndex        =   65
               Top             =   240
               Width           =   735
            End
            Begin VB.Label lblDispenser_name 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "ผู้สั่งจ่าย "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   330
               TabIndex        =   64
               Top             =   630
               Width           =   615
            End
         End
         Begin GridEX20.GridEX GridEX2 
            Height          =   2080
            Left            =   120
            TabIndex        =   11
            Top             =   165
            Width           =   11130
            _ExtentX        =   19632
            _ExtentY        =   3678
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS308.frx":0000
            FormatStyle(2)  =   "frmACCS308.frx":015C
            FormatStyle(3)  =   "frmACCS308.frx":020C
            FormatStyle(4)  =   "frmACCS308.frx":02C0
            FormatStyle(5)  =   "frmACCS308.frx":0398
            FormatStyle(6)  =   "frmACCS308.frx":0450
            FormatStyle(7)  =   "frmACCS308.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS308.frx":0550
         End
      End
      Begin VB.Frame FrameIndex2 
         BackColor       =   &H00E8EFE0&
         Height          =   3375
         Left            =   150
         TabIndex        =   47
         Top             =   1350
         Width           =   11415
         Begin VB.Frame Frame4 
            BackColor       =   &H00E8EFE0&
            Height          =   585
            Left            =   120
            TabIndex        =   59
            Top             =   2670
            Width           =   11145
            Begin VB.CommandButton cmdEdit_money 
               Caption         =   "แก้ไขรายการ"
               Height          =   350
               Left            =   9840
               TabIndex        =   10
               Top             =   150
               Width           =   1200
            End
            Begin EMS.SmartTextBox txtMoney_type 
               Height          =   315
               Left            =   2055
               TabIndex        =   7
               TabStop         =   0   'False
               Top             =   180
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               Alignment       =   2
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
            Begin EMS.SmartTextBox txtMoney_amt 
               Height          =   315
               Left            =   4485
               TabIndex        =   8
               TabStop         =   0   'False
               Top             =   180
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               Alignment       =   1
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
            Begin EMS.SmartTextBox txtMoney_qty 
               Height          =   315
               Left            =   7515
               TabIndex        =   9
               Top             =   180
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   6
               MaxValue        =   999999999
               MaxLength       =   11
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.Label lblMoney_qty 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "จำนวนที่นับได้ "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   6330
               TabIndex        =   62
               Top             =   240
               Width           =   1125
            End
            Begin VB.Label lblMoney_amt 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "มูลค่า"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3450
               TabIndex        =   61
               Top             =   240
               Width           =   975
            End
            Begin VB.Label lblMoney_type 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "ธนบัตร/เหรียญ "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   750
               TabIndex        =   60
               Top             =   240
               Width           =   1275
            End
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   2490
            Left            =   120
            TabIndex        =   6
            Top             =   165
            Width           =   11130
            _ExtentX        =   19632
            _ExtentY        =   4392
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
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
            FormatStyle(1)  =   "frmACCS308.frx":0728
            FormatStyle(2)  =   "frmACCS308.frx":0884
            FormatStyle(3)  =   "frmACCS308.frx":0934
            FormatStyle(4)  =   "frmACCS308.frx":09E8
            FormatStyle(5)  =   "frmACCS308.frx":0AC0
            FormatStyle(6)  =   "frmACCS308.frx":0B78
            FormatStyle(7)  =   "frmACCS308.frx":0C58
            ImageCount      =   0
            PrinterProperties=   "frmACCS308.frx":0C78
         End
      End
      Begin VB.Label lblCheque_amt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "มูลค่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8040
         TabIndex        =   72
         Top             =   5220
         Width           =   585
      End
      Begin VB.Label lblSys_cheque_amt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "มูลค่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8040
         TabIndex        =   71
         Top             =   4860
         Width           =   585
      End
      Begin VB.Label lblAdvance_amt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงินรองจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6750
         TabIndex        =   70
         Top             =   5580
         Width           =   1935
      End
      Begin VB.Label lblAMT 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงินคงเหลือประจำวัน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6750
         TabIndex        =   69
         Top             =   5940
         Width           =   1935
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10230
         TabIndex        =   68
         Top             =   5940
         Width           =   315
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10230
         TabIndex        =   67
         Top             =   5580
         Width           =   315
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10230
         TabIndex        =   58
         Top             =   4860
         Width           =   315
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   10230
         TabIndex        =   57
         Top             =   5220
         Width           =   315
      End
      Begin VB.Label lblCheque_qty 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเช็คที่ได้รับที่ตรวจนับได้ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4380
         TabIndex        =   56
         Top             =   5220
         Width           =   2415
      End
      Begin VB.Label Label27 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ฉบับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7710
         TabIndex        =   55
         Top             =   5220
         Width           =   345
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ฉบับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7710
         TabIndex        =   54
         Top             =   4860
         Width           =   345
      End
      Begin VB.Label lblSys_cheque_qty 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเช็คที่ได้รับคงเหลือในระบบ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4350
         TabIndex        =   53
         Top             =   4860
         Width           =   2445
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1500
         TabIndex        =   52
         Top             =   5565
         Width           =   765
      End
      Begin VB.Label lblCash_amt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงินที่ตรวจนับได้ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   60
         TabIndex        =   51
         Top             =   5220
         Width           =   2205
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3840
         TabIndex        =   50
         Top             =   5220
         Width           =   315
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3840
         TabIndex        =   49
         Top             =   4860
         Width           =   315
      End
      Begin VB.Label lblSys_cash_amt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงินคงเหลือในระบบ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   60
         TabIndex        =   48
         Top             =   4860
         Width           =   2205
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   35
      Top             =   6740
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   36
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS308"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS308"
Private Const SCREEN_ID = "ACCS308"
Private Const TITLE_NAME = " ตรวจนับเงินคงเหลือสิ้นวัน"

Private Const ENTER = "E"
Private Const SEARCH = "S"
Private CountAct As Long
Private iMode As Enum_ScrMode
'Private sOrgCode As String
'Private sOrgID As String
'Private sOrgName As String
Private mClsOrg As clsOrg
Private sService_option As String
Private sCheck_id As String
Private rpt As clsReport

Private mCArray As CgrdArray
Private mCGridEX1 As CGridEX
Private mCArray1 As CgrdArray
Private mCGridEX2 As CGridEX
Private mCArray2 As CgrdArray
Private engine As String
Private mLockedOrg As Boolean

Dim iTemprow As Integer

Private Enum COL1
   MONEY_TYPE = 0
   MONEY_AMT
   QTY
   AMT
   Money_type_id
   count
End Enum

Private Enum COL2
   CHECK = 0
   CHQ_NO
   BANK_NAME_TH
   BANK_BRANCH
   DISPENSER_NAME
   CHQ_AMT
   CHQ_QTY
   CHQ_AMT_QTY
   A2_CHEQUE_ID
   count
End Enum

Private tmpRowcount As Long
Private tmpRowcount_C As Long
Dim blnEOF As Boolean

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetControl(True)
   Call ClearField
   
   mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   mskDate(0).Enabled = True
   cmdCalen(0).Enabled = True
   
   mskDate(0) = ThaiDate(Left$(gCurrentDateTime, 10))
   txtOrgName.Text = gUser.ORG_NAME
   iMode = Add
   Call SetFormMode(iMode)
   GridEX2.AllowEdit = True
   mLock.UnlockUI
   'cmdChackAMT.SetFocus
   'mskOrg.SetFocus
   mskDate(0).SetFocus
   
BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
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
   
   If iMode = edit Then
      Call LoadData
      iMode = Ready
      Call SetFocusGrid
   ElseIf iMode = Add Then
      Call ClearField
      mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      txtOrgName.Text = gUser.ORG_NAME
      iMode = Initial
      mLock.UnlockUI
   End If
   mskOrg.Enabled = (gUser.ORG_CENTER = "Y")

   Call SetMode(Me, iMode)
   Call SetControl(False)
   cmdChackAMT.Visible = False
   cmdEdit_money.Visible = False
'   cmdEdit_CHQ.Visible = False

   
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

Private Sub cmdChackAMT_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If Not ValidateData Then GoTo BEFORE_EXIT


   If GetForMoneyCheck() Then
      Call SumAMT
      cmdEdit_money.Visible = True
'      cmdEdit_CHQ.Visible = True
      cmdSave.Enabled = True
      If GridEX2.rowCount = 0 Then
'         cmdEdit_CHQ.Enabled = False
      End If

   Else
      mCArray1.Clear
      mCArray2.Clear
      mCGridEX1.Rebind
      mCGridEX2.Rebind
      GoTo BEFORE_EXIT
   End If
   
   Call SetFocusGrid
      
  
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChackAMT_Click")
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

   If MsgBox(GetMsg(Delete_Data_Confirm, "การตรวจนับเงินคงเหลือสิ้นวัน"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteData Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearField
   mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME

   Call SetMode(Me, Initial)


BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

'Private Sub cmdEdit_CHQ_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'   Call UpdGridEX2
'   Call SumAMT
'
'BEFORE_EXIT:
'    mLock.UnlockUI
'    Exit Sub
'ErrHandle:
'    mLock.UnlockUI
'    Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_CHQ_Click")
'    MsgBox gErrhandler.LastErrMsg
'    If Not gErrhandler.WriteErrorStackTrace() Then
'        MsgBox gErrhandler.ErrorStack
'    End If
'End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not CanUpdate Then GoTo BEFORE_EXIT

   iMode = edit
   Call SetControl(True)
   Call SetFormMode(iMode)
   GridEX2.AllowEdit = True
'   cmdEdit_money.Visible = True
'   cmdEdit_CHQ.Visible = True
'   mskDate(0).Enabled = False
'   mskOrg.Enabled = False
'   cmdFind.Enabled = False
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus

BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdEdit_money_Click()
 Call UpdGridEX1
 Call SumAMT
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim mErrCode As Long
Dim rpt As clsReport
   If Not mLock.LockUI Then
      Exit Sub
   End If
      Load frmPreview
      Set rpt = New clsRptACCR314
      Call rpt.AddParam(mClsOrg.ORG_ID, "ORG_ID")
      Call rpt.AddParam(mskDate(0).Text, "CHECK_DATE")
      
   
'      Call rpt.AddParam(Trim$(gUser.Org_Code) & Trim$(gUser.Org_SubCode), "ORG_CODE_FROM")
'      Call rpt.AddParam("", "ORG_CODE_TO")
          
      Set rpt.VSPrinter = frmPreview.mSVSP
      If Not rpt.Previews(mErrCode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
      
      Set frmPreview = Nothing
      Set rpt = Nothing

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If iMode = edit Then
      If MsgBox(GetMsg(Edit_Data_Confirm, sDetail) _
                        & vbCrLf & "เงินสด ในระบบ " & txtSys_cash_amt.Text & " บาท " _
                        & " นับได้" & txtCash_amt.Text & "บาท" _
                        & vbCrLf & "เช็ค ในระบบ " & txtSys_cheque_qty.Text & " ฉบับ " _
                        & " มูลค่า " & txtSys_cheque_amt.Text & " บาท " _
                        & " นับได้ " & txtCheque_qty.Text & " ฉบับ " _
                        & " มูลค่า " & txtCheque_amt.Text & " บาท " _
                        , vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   ElseIf iMode = Add Then
      If MsgBox(GetMsg(Add_Data_Confirm, sDetail) _
                        & vbCrLf & "เงินสด ในระบบ " & txtSys_cash_amt.Text & " บาท " _
                        & " นับได้" & txtCash_amt.Text & "บาท" _
                        & vbCrLf & "เช็ค ในระบบ " & txtSys_cheque_qty.Text & " ฉบับ " _
                        & " มูลค่า " & txtSys_cheque_amt.Text & " บาท " _
                        & " นับได้ " & txtCheque_qty.Text & " ฉบับ " _
                        & " มูลค่า " & txtCheque_amt.Text & " บาท " _
                        , vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   End If
   
   If Not SaveData Then GoTo BEFORE_EXIT
   
   sService_option = ENTER
   Call LoadData
   If GridEX1.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
'   Call HilightGridIndex(tempRow)
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)
   cmdChackAMT.Visible = False
'   cmdEdit_CHQ.Visible = False
   cmdEdit_money.Visible = False
   GridEX2.AllowEdit = False
   
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrg.Enabled = True
      cmdFind.Enabled = True
   End If
   
   mskDate(0).Enabled = True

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

'   frmACCS308s.Show vbModal
'   Call Unload(frmACCS308s)
'   Set frmACCS308s = Nothing

Dim frm As frmACCS308s


   Set frm = New frmACCS308s
   frm.Show vbModal
   If frm.SelectCancel Then
      GoTo BEFORE_EXIT
   End If
   sCheck_id = frm.gCHECK_ID
   'sOrgID = gUser.ORG_ID
   sService_option = SEARCH
   mskDate(0).Text = frm.gCHECK_DATE
   mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   If Not ValidateData Then GoTo BEFORE_EXIT
   If LoadData() Then
      iMode = Ready
      Call SumAMT
   Else
      Call ClearField
      iMode = Initial
      GoTo BEFORE_EXIT
   End If

   Call SetMode(Me, iMode)
   Call SetFocusGrid
'   mskDate(0).Enabled = False
'   cmdCalen(0).Enabled = False

   

BEFORE_EXIT:
   Set frm = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MyView2Click", gErrhandler.LastErrMsg
End Sub




Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetFocusGrid
   mLock.UnlockUI
   If FrameIndex2.Visible Then mCGridEX1.Grid.SetFocus

   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckChequeCount()
On Error GoTo ErrHandle

   Dim countChk As Long
   Dim chequeAmt As Double
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Row As Long
   Dim i As Long
   Row = GridEX2.Row
   If GridEX2.COL <> 1 Then GoTo BEFORE_EXIT
      
   If mCArray2(Row, COL2.CHECK) = "1" Or mCArray2(Row, COL2.CHECK) = "-1" Then
     mCArray2(Row, COL2.CHECK) = "0"
   Else: mCArray2(Row, COL2.CHECK) = "1"
   End If
   
   
   For i = 1 To mCArray2.ItemCount
      If mCArray2(i, COL2.CHECK) = "1" Or mCArray2(i, COL2.CHECK) = "-1" Then
         countChk = countChk + 1
         chequeAmt = chequeAmt + Format_Number(mCArray2(i, COL2.CHQ_AMT))
      End If
   Next i
   txtCheque_qty.Text = countChk
   txtCheque_amt.Text = Format_Number(chequeAmt)
   
   GridEX2.Rebind
   GridEX2.Row = Row
   
   If GridEX2.rowCount < 1 Then GoTo BEFORE_EXIT
'   chk1.value = 0
'   For i = 1 To mArray.ItemCount
'      If mArray(i, CONS1_COL_CHK) = "" Or mArray(i, CONS1_COL_CHK) = "0" Then chk1.value = 0: GoTo BEFORE_EXIT
'   Next i
'
'   chk1.value = 1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckChequeCount")
   Err.Raise gErrhandler.LastErrNo, "CheckChequeCount", gErrhandler.LastErrMsg
End Sub



Private Sub GridEX2_Change()
On Error GoTo ErrHandle

'   Call CheckChequeCount
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEX2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub GridEX2_Click()
On Error GoTo ErrHandle

   Call CheckChequeCount
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEX2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridEX2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetFocusGrid
   mLock.UnlockUI
   If FrameIndex1.Visible Then mCGridEX2.Grid.SetFocus
   
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEX2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
         obj.Text = ""
      End If
   Next obj
   
   If mCArray1.ItemCount > 0 Then
      mCArray1.Clear
      mCGridEX1.Rebind
   End If
   If mCArray2.ItemCount > 0 Then
      mCArray2.Clear
      mCGridEX2.Rebind
   End If
   If iMode = Ready Then
      iMode = Initial
      Call SetMode(Me, iMode)
   End If
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskDate_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim obj As control
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If iMode = Add Then GoTo BEFORE_EXIT
   If Not Trim$(mskDate(0).Text) = gConstOrgFormat Then
      sService_option = ENTER

      If Not ValidateData Then GoTo BEFORE_EXIT
      If LoadData() Then
         Call SumAMT
         iMode = Ready
      Else
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Text = ""
            End If
         Next obj
         txtOrgName.Text = mClsOrg.ORG_NAME  'sOrgName
         mCArray1.Clear
         mCArray2.Clear
         mCGridEX1.Rebind
         mCGridEX2.Rebind
         iMode = Initial
         GoTo BEFORE_EXIT
      End If
   Call SetMode(Me, iMode)
   Call SetFocusGrid
   Call SetControl(False)

   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next obj
   
   If mCArray1.ItemCount > 0 Then
      mCArray1.Clear
      mCGridEX1.Rebind
   End If
   If mCArray2.ItemCount > 0 Then
      mCArray2.Clear
      mCGridEX2.Rebind
   End If
   iMode = Initial
   Call SetFocusGrid
   Call SetMode(Me, iMode)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim obj As control
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         sService_option = ENTER
         If Not ValidateData Then GoTo BEFORE_EXIT
         If LoadData() Then
            Call SumAMT
            iMode = Ready
         Else
   
            For Each obj In Me
               If TypeOf obj Is SmartTextBox Then
                  obj.Text = ""
               End If
            Next obj
            'txtOrgName.Text = sOrgName
            txtOrgName.Text = mClsOrg.ORG_NAME
            mCArray1.Clear
            mCArray2.Clear
            mCGridEX1.Rebind
            mCGridEX2.Rebind
            iMode = Initial
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   Call SetMode(Me, iMode)

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(Index As Integer)
   If Index = 0 Then
      FrameIndex1.Visible = False
      FrameIndex2.Visible = True
'      If tmpRowcount <= 0 Then
'         cmdEdit.Enabled = False
'      Else
'         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
'      End If
   Else
      FrameIndex1.Visible = True
      FrameIndex2.Visible = False
'      If tmpRowcount_C <= 0 Then
'         cmdEdit.Enabled = False
'      Else
'         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
'      End If
   End If
End Sub

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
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
Private Sub cmdFind_Click()
      Call OnCmdOrgClick(mskOrg, txtOrgName)
End Sub
'Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
'On Error GoTo ErrHandle
'Dim Frm As frmACCS137
'Dim sOrgCode As String
'Set Frm = New frmACCS137
'
'Frm.gAmphur_Level = "Y"
'Frm.gService_Type = gUser.ORG_LEVEL
'Frm.gService_Option = gOrgIntType.Internal
'Frm.gWITH_IN_ORG_LOGIN = FLAG_N
'Frm.gINCLUDE_SUB_ORG = FLAG_Y
'Frm.gCase = gConstCaseE8_EMSS808
'Frm.gSCREEN_ID = "EMSS815"
'Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
'Frm.Show vbModal
'If Not Frm.SelectCancel Then
'   sOrgCode = Frm.gORG_CODE
'   mskAd.Text = sOrgCode & "-" & Frm.gORG_SUBCODE
'   If Not GetOrg_Acc(mClsOrg, mskAd) Then Exit Sub
'   mskAd.Text = sOrgCode
'   mskAd.Tag = Frm.gORG_ID
'   txtOrgName.Text = Frm.gORG_NAME
'   mLock.UnlockUI
'   If mskAd.Enabled Then mskAd.SetFocus
'End If
'Unload Frm
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
'   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
'End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   SmartTab1.DrawImage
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
'On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX1 = New CGridEX
   Set mCArray1 = New CgrdArray
   Set mCGridEX2 = New CGridEX
   Set mCArray2 = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)

   Call InitForm_Style(Me, True, True)
   Call initGrid1
   Call initGrid2
   SmartTab1.AddMenu ("เงินสด")
   SmartTab1.AddMenu ("เช็คที่ได้รับ")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   FrameIndex2.Visible = True
   FrameIndex1.Visible = False
   
   If GridEX1.ItemCount > 0 Or GridEX2.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   Call SetMode(Me, iMode)
   Call SetControl(False)
   
   mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrgName.Text = gUser.ORG_NAME
   
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
      mskOrg.Enabled = True
      cmdFind.Enabled = True
   Else
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
   
   cmdChackAMT.Visible = False
   cmdEdit_money.Visible = False
'   cmdEdit_CHQ.Visible = False
   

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
Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Call ClickCalendar(mskDate.Item(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
         obj.Text = ""
      End If
   Next obj
   
   If mCArray1.ItemCount > 0 Then
      mCArray1.Clear
      mCGridEX1.Rebind
   End If
   If mCArray2.ItemCount > 0 Then
      mCArray2.Clear
      mCGridEX2.Rebind
   End If
   



BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid1()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns1() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX1 = New CGridEX
Set mCArray1 = New CgrdArray
''''GRID1

m_TotalWidth = 20
   Call Grid_Init_Default(GridEX1, True, True, True)
   Call AddGridColumn(m_GXColumns1, m_ColCount, jgexText, jgexEditNone, "ธนบัตร / เหรียญ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns1, m_ColCount, jgexText, jgexEditNone, "มูลค่า", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns1, m_ColCount, jgexText, jgexEditNone, "จำนวนที่นับได้", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns1, m_ColCount, jgexText, jgexEditNone, "มูลค่ารวม", 5, jgexAlignRight)
   Call CrateGrid(GridEX1, m_GXColumns1, m_TotalWidth, 280)
   Call mCArray1.Init(COL1.count)
   Call mCGridEX1.InitObject(GridEX1, mCArray1, , False)
   
   GridEX1.Columns(COL1.MONEY_TYPE + 1).Width = 2000
   GridEX1.Columns(COL1.MONEY_AMT + 1).Width = 2600
   GridEX1.Columns(COL1.QTY + 1).Width = 2000
   GridEX1.Columns(COL1.AMT + 1).Width = 2600
   
   mCGridEX1.AutoSortColumn = False
   mCGridEX1.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns2() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX2 = New CGridEX
Set mCArray2 = New CgrdArray
''''GRID2
m_TotalWidth = 27
   Call Grid_Init_Default(GridEX2, False, True, True)
   Call AddGridColumn(m_GXColumns2, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns2, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns2, m_ColCount, jgexText, jgexEditNone, "ธนาคาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns2, m_ColCount, jgexText, jgexEditNone, "สาขา", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns2, m_ColCount, jgexText, jgexEditNone, "ผู้สั่งจ่าย", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns2, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call CrateGrid(GridEX2, m_GXColumns2, m_TotalWidth, 300)
   Call mCArray2.Init(COL2.count)
   Call mCGridEX2.InitObject(GridEX2, mCArray2, , False)
   GridEX2.Columns(1).Width = 750
   GridEX2.Columns(2).Width = 1260
   GridEX2.Columns(3).Width = 2430
   GridEX2.Columns(4).Width = 2130
   GridEX2.Columns(5).Width = 2670
   GridEX2.Columns(6).Width = 1350
   mCGridEX2.AutoSortColumn = False
   mCGridEX2.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim Rowcount_m As Long
   Dim Rowcount_c As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim sMoneyType As String
   Dim chqCount As String
   Dim chqAmount As String
   Dim dCheque_qty As Double
   Dim dCheque_amt As Double

   LoadData = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_ID", sCheck_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIALY_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_GetMoneyCheck", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   sCheck_id = SASDGetValue(gSaSc, rcode, "CHECK_ID")
   'sOrgID = SASDGetValue(gSaSc, rcode, "ORG_ID")

   mskDate(0).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CHECK_DATE"))
   txtSys_cash_amt.Text = FormatNumber(SASDGetValue(gSaSc, rcode, "SYS_CASH_AMT"))
   txtSys_cheque_qty.Text = SASDGetValue(gSaSc, rcode, "SYS_CHEQUE_QTY")
   txtSys_cheque_amt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "SYS_CHEQUE_AMT"))
   txtAdvance_amt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "ADVANCE_AMT"))
   txtRemark.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
      
   Rowcount_m = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_M"))
   If Rowcount_m > 0 Then
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, ColumnPipe, Rowcount_m, COL1.count, rcode)
      Call cls.SetValue(COL1.MONEY_TYPE, "MONEY_TYPE")
      Call cls.SetValue(COL1.MONEY_AMT, "MONEY_AMT")
      Call cls.SetValue(COL1.QTY, "QTY")
      Call cls.SetValue(COL1.AMT, "AMT")
      Call cls.SetValue(COL1.Money_type_id, "MONEY_TYPE_ID")
      mCArray1.Clear
      ReDim pData(COL1.count) As String
      For i = 0 To Rowcount_m - 1
      
         sMoneyType = cls.GetValue(COL1.MONEY_TYPE)
         Select Case sMoneyType
         Case 1
            pData(COL1.MONEY_TYPE) = "ธนบัตร"
         Case 2
            pData(COL1.MONEY_TYPE) = "เหรียญ"
         End Select
         pData(COL1.MONEY_AMT) = Format_Number(cls.GetValue(COL1.MONEY_AMT))
         pData(COL1.QTY) = Format_Number(cls.GetValue(COL1.QTY), 0)
         pData(COL1.AMT) = Format_Number(cls.GetValue(COL1.AMT))
         pData(COL1.Money_type_id) = cls.GetValue(COL1.Money_type_id)
         mCArray1.Add pData
      Next i
   End If

   Rowcount_c = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_C"))
   If Rowcount_c > 0 Then
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, ColumnPipe, Rowcount_c, COL2.count, rcode)
      Call cls.SetValue(COL2.CHQ_NO, "RV_CHEQUE_NO")
      Call cls.SetValue(COL2.BANK_NAME_TH, "BANK_NAME_TH")
      Call cls.SetValue(COL2.BANK_BRANCH, "RV_CHEQUE_BRANCH")
      Call cls.SetValue(COL2.DISPENSER_NAME, "DISPENSER_NAME")
      Call cls.SetValue(COL2.CHQ_AMT, "RV_CHEQUE_AMT")
      Call cls.SetValue(COL2.CHQ_QTY, "CHEQUE_COUNT")
      Call cls.SetValue(COL2.A2_CHEQUE_ID, "A2_CHEQUE_ID")
      mCArray2.Clear
      ReDim pData(COL2.count) As String
      For i = 0 To Rowcount_c - 1
         pData(COL2.CHQ_NO) = cls.GetValue(COL2.CHQ_NO)
         pData(COL2.BANK_NAME_TH) = cls.GetValue(COL2.BANK_NAME_TH)
         pData(COL2.BANK_BRANCH) = cls.GetValue(COL2.BANK_BRANCH)
         pData(COL2.DISPENSER_NAME) = cls.GetValue(COL2.DISPENSER_NAME)
         chqAmount = cls.GetValue(COL2.CHQ_AMT)
         pData(COL2.CHQ_AMT) = Format_Number(chqAmount)
         chqCount = cls.GetValue(COL2.CHQ_QTY)
         pData(COL2.CHQ_QTY) = Format_Number(chqCount, 0)
         If CInt(chqCount) > 0 Then
            pData(COL2.CHQ_AMT_QTY) = Format_Number(chqAmount)
            pData(COL2.CHECK) = "1"
         Else
            pData(COL2.CHQ_AMT_QTY) = Format_Number(0)
            pData(COL2.CHECK) = "0"
         End If
         pData(COL2.A2_CHEQUE_ID) = cls.GetValue(COL2.A2_CHEQUE_ID)
         mCArray2.Add pData
      Next i
   End If

   tmpRowcount = Rowcount_m
   tmpRowcount_C = Rowcount_c

   mCGridEX1.Rebind
   mCGridEX2.Rebind
   
   dCheque_qty = 0
   dCheque_amt = 0
   For i = 0 To GridEX2.rowCount
    dCheque_qty = dCheque_qty + val(UnFormat_Number(mCArray2(i, COL2.CHQ_QTY)))
    dCheque_amt = dCheque_amt + (val(UnFormat_Number(mCArray2(i, COL2.CHQ_AMT))) * val(UnFormat_Number(mCArray2(i, COL2.CHQ_QTY))))
   Next i
   txtCheque_qty.Text = Format_Number(str$(dCheque_qty))
   txtCheque_amt.Text = Format_Number(str$(dCheque_amt))
   
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function GetForMoneyCheck() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim Rowcount_m As Long
Dim Rowcount_c As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
Dim sMoneyType As String
Dim dAMT As Double


   GetForMoneyCheck = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_GetForMoneyCheck", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   
   rowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   txtSys_cash_amt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "SYS_CASH_AMT"))
   txtSys_cheque_qty.Text = Format_Number(SASDGetValue(gSaSc, rcode, "SYS_CHEQUE_QTY"), 0)
   txtSys_cheque_amt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "SYS_CHEQUE_AMT"))
   txtAdvance_amt.Text = Format_Number(SASDGetValue(gSaSc, rcode, "ADVANCE_AMT"))

   
   Rowcount_m = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_M"))
   If Rowcount_m > 0 Then
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, ColumnPipe, Rowcount_m, COL1.count, rcode)
      Call cls.SetValue(COL1.MONEY_TYPE, "MONEY_TYPE")
      Call cls.SetValue(COL1.MONEY_AMT, "MONEY_AMT")
      Call cls.SetValue(COL1.Money_type_id, "MONEY_TYPE_ID")
      mCArray1.Clear
      ReDim pData(COL1.count) As String
      For i = 0 To Rowcount_m - 1
      
         sMoneyType = cls.GetValue(COL1.MONEY_TYPE)
         Select Case sMoneyType
         Case 1
            pData(COL1.MONEY_TYPE) = "ธนบัตร"
         Case 2
            pData(COL1.MONEY_TYPE) = "เหรียญ"
         End Select
         pData(COL1.MONEY_AMT) = Format_Number(cls.GetValue(COL1.MONEY_AMT))
         pData(COL1.Money_type_id) = cls.GetValue(COL1.Money_type_id)
         mCArray1.Add pData
      Next i
   End If
   
   Rowcount_c = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT_C"))
   If Rowcount_c > 0 Then
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, ColumnPipe, Rowcount_c, COL2.count, rcode)
      Call cls.SetValue(COL2.CHQ_NO, "CHQ_NO")
      Call cls.SetValue(COL2.BANK_NAME_TH, "BANK_NAME_TH")
      Call cls.SetValue(COL2.BANK_BRANCH, "BANK_BRANCH")
      Call cls.SetValue(COL2.DISPENSER_NAME, "DISPENSER_NAME")
      Call cls.SetValue(COL2.CHQ_AMT, "CHQ_AMT")
      Call cls.SetValue(COL2.A2_CHEQUE_ID, "A2_CHEQUE_ID")
      mCArray2.Clear
      ReDim pData(COL2.count) As String
      For i = 0 To Rowcount_c - 1
         pData(COL2.CHECK) = 0
         pData(COL2.CHQ_NO) = cls.GetValue(COL2.CHQ_NO)
         pData(COL2.BANK_NAME_TH) = cls.GetValue(COL2.BANK_NAME_TH)
         pData(COL2.BANK_BRANCH) = cls.GetValue(COL2.BANK_BRANCH)
         pData(COL2.DISPENSER_NAME) = cls.GetValue(COL2.DISPENSER_NAME)
         pData(COL2.CHQ_AMT) = Format_Number(cls.GetValue(COL2.CHQ_AMT))
         pData(COL2.A2_CHEQUE_ID) = cls.GetValue(COL2.A2_CHEQUE_ID)
         mCArray2.Add pData
      Next i
   End If
   
   mCGridEX1.Rebind
   mCGridEX2.Rebind
   GetForMoneyCheck = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetForMoneyCheck")
   Err.Raise gErrhandler.LastErrNo, "GetForMoneyCheck", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX1 = Nothing
   Set mCArray1 = Nothing
   Set mCGridEX2 = Nothing
   Set mCArray2 = Nothing
   Set frmACCS308 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next obj

   
   If mCArray1.ItemCount > 0 Then
      mCArray1.Clear
      mCGridEX1.Rebind
   End If
   If mCArray2.ItemCount > 0 Then
      mCArray2.Clear
      mCGridEX2.Rebind
   End If
   
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
'   If mCArray1.ItemCount <= 0 Then GoTo BEFORE_EXIT
'   If GridEX1.row < 1 Then GoTo BEFORE_EXIT
   If Not mCArray1.ItemCount <= 0 Then
      If Not GridEX1.Row < 1 Then
         txtMoney_type.Text = mCArray1(GridEX1.Row, COL1.MONEY_TYPE)
         txtMoney_amt.Text = mCArray1(GridEX1.Row, COL1.MONEY_AMT)
         txtMoney_qty.Text = mCArray1(GridEX1.Row, COL1.QTY)
      End If
   End If
   
   If Not mCArray2.ItemCount <= 0 Then
      If Not GridEX2.Row < 1 Then
         txtCHQ_NO.Text = mCArray2(GridEX2.Row, COL2.CHQ_NO)
         txtBank_name.Text = mCArray2(GridEX2.Row, COL2.BANK_NAME_TH)
         txtBank_branch.Text = mCArray2(GridEX2.Row, COL2.BANK_BRANCH)
         txtDispenser_name.Text = mCArray2(GridEX2.Row, COL2.DISPENSER_NAME)
         txtCHQ_AMT.Text = mCArray2(GridEX2.Row, COL2.CHQ_AMT)
'         txtCHQ_QTY.Text = mCArray2(GridEX2.row, COL2.CHQ_QTY)
'         txtCHQ_AMT_QTY.Text = mCArray2(GridEX2.row, COL2.CHQ_AMT_QTY)
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetFormMode(pMode As Enum_ScrMode)
   If pMode = Add Then
      mskOrg.Enabled = False
      cmdSave.Enabled = False
      cmdChackAMT.Visible = True
   ElseIf pMode = edit Then
      cmdEdit_money.Visible = True
'      cmdEdit_CHQ.Visible = True
      mskDate(0).Enabled = False
      mskOrg.Enabled = False
      cmdFind.Enabled = False
'      cmdEdit_CHQ.Enabled = (GridEX2.rowCount <> 0)
   End If
   Call SetMode(Me, pMode)

End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If

      If TypeOf obj Is CheckBox Then
         obj.Enabled = pFlag
      End If
      
      If TypeOf obj Is ComboBox Then
         obj.Enabled = pFlag
      End If
   Next
   
   GridEX2.Columns(1).Selectable = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim clsOrg As clsOrg
   
   'Set clsOrg = New clsOrg
   
   If Trim$(mskOrg.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         txtOrgName.Text = mClsOrg.ORG_NAME
      Else
         GoTo BEFORE_EXIT
      End If

   End If
   
   If Not AccValidate_Date(mskDate(0).Text, lblDate.Caption, True, True, True) Then
      mLock.UnlockUI
      If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If Trim$(mskDate(0).Text) = gConstMskDate Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblDate.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If mskDate(0).Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
'      GoTo BEFORE_EXIT
'   End If
'   If Not Validate_Date(mskDate(0).Text, False, , "วันที่", , False) Then
'      mLock.UnlockUI
'      If mskOrg.Visible And mskDate(0).Enabled Then mskDate(0).SetFocus
'      GoTo BEFORE_EXIT
'   End If

   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function UpdGridEX1()

Dim dMoney_AMT As Double
Dim dMoney_qty As Double
Dim dAMT As Double

   iTemprow = GridEX1.Row
   dMoney_AMT = val(UnFormat_Number(Trim$(txtMoney_amt.Text)))
   dMoney_qty = val(UnFormat_Number(Trim$(txtMoney_qty.Text)))
   dAMT = dMoney_AMT * dMoney_qty
   mCArray1(GridEX1.Row, COL1.QTY) = txtMoney_qty.Text
   mCArray1(GridEX1.Row, COL1.AMT) = Format_Number(str$(dAMT))
   mCGridEX1.Rebind
   GridEX1.Row = iTemprow
   Call SetFocusGrid

End Function
Private Function UpdGridEX2()

Dim dCHQ_qty As Double
Dim dCHQ_amt As Double
Dim dAMT As Double

   iTemprow = GridEX2.Row
'   dCHQ_qty = val(UnFormat_Number(Trim$(txtCHQ_QTY.Text)))
   dCHQ_amt = val(UnFormat_Number(Trim$(txtCHQ_AMT.Text)))
   dAMT = dCHQ_amt * dCHQ_qty
   
'   mCArray2(GridEX2.row, COL2.CHQ_QTY) = txtCHQ_QTY.Text
   mCArray2(GridEX2.Row, COL2.CHQ_AMT_QTY) = Format_Number(str$(dAMT))

   mCGridEX2.Rebind
   GridEX2.Row = iTemprow
   Call SetFocusGrid

End Function


Private Function SumAMT()
Dim dCach_amt As Double
Dim dCheque_qty As Double
Dim dCheque_amt As Double
Dim dAMT As Double
Dim i As Integer

   dCach_amt = 0
   For i = 0 To GridEX1.rowCount
     dCach_amt = dCach_amt + val(UnFormat_Number(mCArray1(i, COL1.AMT)))
   Next i
   txtCash_amt.Text = Format_Number(str$(dCach_amt))
   
   dAMT = val(UnFormat_Number(Trim$(txtCash_amt.Text))) - val(UnFormat_Number(Trim$(txtAdvance_amt.Text)))
   txtAMT.Text = Format_Number(str$(dAMT))
   
   dCheque_qty = 0
   dCheque_amt = 0
   For i = 0 To GridEX2.rowCount
     dCheque_qty = dCheque_qty + val(UnFormat_Number(mCArray2(i, COL2.CHQ_QTY)))
     dCheque_amt = dCheque_amt + (val(UnFormat_Number(mCArray2(i, COL2.CHQ_AMT))) * val(UnFormat_Number(mCArray2(i, COL2.CHQ_QTY))))
   Next i
   txtCheque_qty.Text = Format_Number(str$(dCheque_qty))
   txtCheque_amt.Text = Format_Number(str$(dCheque_amt))
   
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sCheck_date As String
   Dim sSys_cash_amt As String
   Dim sSys_cheque_qty As String
   Dim sSys_cheque_amt As String
   Dim sAdvance_amt As String
   Dim sRemark As String
   Dim iRow_count_cs As Integer
   Dim sMoney_type_id As String
   Dim sQTY As String
   Dim sAMT As String
   Dim iRow_count_cq As Integer
   Dim sA2_Cheque_ID As String
   Dim sMoneyType As String

   
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String
   Dim i As Long

   SaveData = False
   
   sCheck_date = DateDMY2YMD(mskDate(0).Text)
   sSys_cash_amt = UnFormat_Number(Trim$(txtSys_cash_amt.Text))
   sSys_cheque_qty = Trim$(txtSys_cheque_qty.Text)
   sSys_cheque_amt = UnFormat_Number(Trim$(txtSys_cheque_amt.Text))
   sAdvance_amt = UnFormat_Number(Trim$(txtAdvance_amt.Text))
   sRemark = Trim$(txtRemark.Text)
   
   iRow_count_cs = 0
   iRow_count_cq = 0
    
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_DATE", sCheck_date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SYS_CASH_AMT", sSys_cash_amt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SYS_CHEQUE_QTY", sSys_cheque_qty) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SYS_CHEQUE_AMT", sSys_cheque_amt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADVANCE_AMT", sAdvance_amt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   
   
   For i = 0 To GridEX1.rowCount - 1
      If mCArray1(i + 1, COL1.QTY) = "" Or mCArray1(i + 1, COL1.QTY) = "0" Then GoTo CONTINUE
         If Not SASDAddVar_Array(gSaSc, pSASD, "MONEY_TYPE_ID", mCArray1(i + 1, COL1.Money_type_id), iRow_count_cs) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "QTY", UnFormat_Number(mCArray1(i + 1, COL1.QTY), 0), iRow_count_cs) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "AMT", val(UnFormat_Number(mCArray1(i + 1, COL1.AMT))), iRow_count_cs) Then GoTo BEFORE_EXIT
      iRow_count_cs = iRow_count_cs + 1
CONTINUE:
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_CS", iRow_count_cs) Then GoTo BEFORE_EXIT
   
   iRow_count_cq = 0
   For i = 0 To GridEX2.rowCount - 1
      If mCArray2(i + 1, COL2.CHECK) = "1" Or mCArray2(i + 1, COL2.CHECK) = "-1" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "A2_CHEQUE_ID", mCArray2(i + 1, COL2.A2_CHEQUE_ID), iRow_count_cq) Then GoTo BEFORE_EXIT
         iRow_count_cq = iRow_count_cq + 1
      End If
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_CQ", iRow_count_cq) Then GoTo BEFORE_EXIT
   
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A3_InsMoneyCheck", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "U") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "CHECK_ID", sCheck_id) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A3_UpdMoneyCheck", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   
   SaveData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   DeleteData = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_ID", sCheck_id) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_DelMoneyCheck", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function



Private Function CanUpdate() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sCheck_date  As String

   CanUpdate = False
   sCheck_date = DateDMY2YMD(mskDate(0).Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_DATE", sCheck_date) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "T") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_UpdMoneyCheck", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   
   CanUpdate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function


Private Sub txtCheque_qty_Change()
On Error GoTo ErrHandle

'   txtCHQ_AMT_QTY.Text = Format_Number(UnFormat_Number(txtCHQ_AMT.Text))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCheque_qty_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub txtCHQ_QTY_Change()
'On Error GoTo ErrHandle
'
'   If Len(txtCHQ_QTY.Text) = 0 Then
'      txtCHQ_AMT_QTY.Text = ""
'      GoTo BEFORE_EXIT
'   ElseIf Not IsNumeric(txtCHQ_QTY.Text) Then
'      txtCHQ_AMT_QTY.Text = ""
'      GoTo BEFORE_EXIT
'   End If
'
'   txtCHQ_AMT_QTY.Text = Format_Number(CDbl(txtCHQ_QTY.Text) * CDbl(txtCHQ_AMT.Text))
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtCHQ_QTY_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtMoney_qty_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtMoney_qty)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMoney_qty_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
