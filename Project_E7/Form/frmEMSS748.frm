VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS748 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS748.frx":0000
   ClientHeight    =   7005
   ClientLeft      =   1905
   ClientTop       =   1410
   ClientWidth     =   11895
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7005
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   Begin VB.Frame pnlMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลการปรับ"
      Height          =   6675
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   11535
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   150
         TabIndex        =   23
         Top             =   2310
         Width           =   10005
         _ExtentX        =   17648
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
      Begin VB.Frame fraHead 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ถึง"
         Height          =   1905
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   11295
         Begin VB.OptionButton optSUPPLIER_TYPE 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บริษัท"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   1
            Left            =   9330
            TabIndex        =   20
            Top             =   1200
            Width           =   1215
         End
         Begin VB.OptionButton optSUPPLIER_TYPE 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ท่าน/ห้าง"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   8250
            TabIndex        =   19
            Top             =   1200
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtF1281_NO 
            Height          =   315
            Left            =   2040
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   60
            Width           =   1575
            _ExtentX        =   2778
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
         Begin EMS.SmartTextBox txtF101_NO 
            Height          =   315
            Left            =   2040
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   420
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
         Begin EMS.SmartTextBox txtF128_NO 
            Height          =   315
            Left            =   2040
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   780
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
         Begin EMS.SmartTextBox txtSUPPLIER_NAME 
            Height          =   315
            Left            =   5040
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1140
            Width           =   3015
            _ExtentX        =   5318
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
         Begin MSMask.MaskEdBox mskF1281_DATE 
            Height          =   300
            Left            =   5040
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   60
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskF101_DATE 
            Height          =   300
            Left            =   5040
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   420
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskF128_DATE 
            Height          =   300
            Left            =   5040
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   780
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskEXPIRE_DATE 
            Height          =   300
            Left            =   2040
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1140
            Width           =   1035
            _ExtentX        =   1826
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtFINE_REMARK 
            Height          =   315
            Left            =   2040
            TabIndex        =   22
            Top             =   1500
            Width           =   9135
            _ExtentX        =   16113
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
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   195
            Left            =   1305
            TabIndex        =   21
            Top             =   1560
            Width           =   675
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขาย/ผู้รับจ้าง"
            Height          =   195
            Left            =   3945
            TabIndex        =   17
            Top             =   1170
            Width           =   990
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   255
            Left            =   4320
            TabIndex        =   13
            Top             =   810
            Width           =   615
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันสิ้นสุดการส่งมอบ"
            Height          =   195
            Left            =   585
            TabIndex        =   15
            Top             =   1170
            Width           =   1350
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบขอซื้อ/จ้างเลขที่"
            Height          =   195
            Left            =   690
            TabIndex        =   11
            Top             =   810
            Width           =   1245
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   255
            Left            =   4320
            TabIndex        =   9
            Top             =   450
            Width           =   615
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4320
            TabIndex        =   5
            Top             =   90
            Width           =   615
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบสั่งซื้อ/ใบสั่งจ้างเลขที่"
            Height          =   195
            Left            =   345
            TabIndex        =   7
            Top             =   450
            Width           =   1590
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ใบตรวจรับเลขที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   720
            TabIndex        =   3
            Top             =   90
            Width           =   1215
         End
      End
      Begin VB.Frame pnlF143 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Height          =   3885
         Left            =   150
         TabIndex        =   103
         Top             =   2670
         Width           =   11295
         Begin VB.CommandButton cmdSave 
            Caption         =   "บันทึก"
            Height          =   300
            Index           =   1
            Left            =   8940
            TabIndex        =   89
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิก"
            Height          =   300
            Index           =   1
            Left            =   10080
            TabIndex        =   90
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่ม"
            Height          =   300
            Index           =   1
            Left            =   120
            TabIndex        =   85
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdPrint 
            Caption         =   "พิมพ์"
            Height          =   300
            Index           =   1
            Left            =   4680
            TabIndex        =   88
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบ"
            Height          =   300
            Index           =   1
            Left            =   2400
            TabIndex        =   87
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไข"
            Height          =   300
            Index           =   1
            Left            =   1260
            TabIndex        =   86
            Top             =   3450
            Width           =   1100
         End
         Begin VB.Frame fraF143 
            BackColor       =   &H00E8EFE0&
            Height          =   3255
            Left            =   120
            TabIndex        =   104
            Top             =   90
            Width           =   11055
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   4
               Left            =   6900
               Style           =   1  'Graphical
               TabIndex        =   69
               TabStop         =   0   'False
               Top             =   1770
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   3
               Left            =   3420
               Style           =   1  'Graphical
               TabIndex        =   66
               TabStop         =   0   'False
               Top             =   1770
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   2
               Left            =   3420
               Style           =   1  'Graphical
               TabIndex        =   57
               TabStop         =   0   'False
               Top             =   1380
               Width           =   315
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   1
               Left            =   6885
               Style           =   1  'Graphical
               TabIndex        =   50
               TabStop         =   0   'False
               Top             =   210
               Width           =   315
            End
            Begin EMS.SmartTextBox txtF143_NO 
               Height          =   315
               Left            =   2280
               TabIndex        =   48
               Top             =   210
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Left            =   5760
               TabIndex        =   49
               Top             =   210
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtF143_FINE_PERDAY 
               Height          =   315
               Left            =   5760
               TabIndex        =   59
               Top             =   1380
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtF143_AUTH_TEL 
               Height          =   315
               Left            =   5760
               TabIndex        =   76
               Top             =   2160
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Index           =   2
               Left            =   2280
               TabIndex        =   56
               Top             =   1380
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   3
               Left            =   2280
               TabIndex        =   65
               Top             =   1770
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Index           =   4
               Left            =   5760
               TabIndex        =   68
               Top             =   1770
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtFINE_DAY 
               Height          =   315
               Left            =   9045
               TabIndex        =   62
               TabStop         =   0   'False
               Top             =   1380
               Width           =   1185
               _ExtentX        =   2090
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
            Begin EMS.SmartTextBox txtFINE_AMOUNT 
               Height          =   315
               Left            =   9045
               TabIndex        =   71
               TabStop         =   0   'False
               Top             =   1770
               Width           =   1185
               _ExtentX        =   2090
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
            Begin EMS.SmartTextBox txtF143_INFORM 
               Height          =   315
               Left            =   2280
               TabIndex        =   54
               Top             =   990
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF143_SUBJECT 
               Height          =   315
               Left            =   2280
               TabIndex        =   52
               Top             =   600
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF143_AUTH_SECTION 
               Height          =   315
               Left            =   2280
               TabIndex        =   74
               Top             =   2160
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF143_UPDATE_DATETIME 
               Height          =   315
               Left            =   9270
               TabIndex        =   84
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1605
               _ExtentX        =   2831
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin EMS.SmartTextBox txtF143_UPDATE_USER 
               Height          =   315
               Left            =   6510
               TabIndex        =   82
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1620
               _ExtentX        =   2858
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin EMS.SmartTextBox txtF143_CREATE_DATETIME 
               Height          =   315
               Left            =   3390
               TabIndex        =   80
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1605
               _ExtentX        =   2831
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin EMS.SmartTextBox txtF143_CREATE_USER 
               Height          =   315
               Left            =   780
               TabIndex        =   78
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1620
               _ExtentX        =   2858
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin VB.Label lblF143_CREATE_USER 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้สร้าง"
               Height          =   255
               Left            =   180
               TabIndex        =   77
               Top             =   2850
               Width           =   495
            End
            Begin VB.Label lblF143_CREATE_DATE 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สร้าง"
               Height          =   375
               Left            =   2520
               TabIndex        =   79
               Top             =   2850
               Width           =   735
            End
            Begin VB.Label lblF143_UPDATE_DATE 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ปรับปรุง"
               Height          =   375
               Left            =   8190
               TabIndex        =   83
               Top             =   2850
               Width           =   975
            End
            Begin VB.Label lblF143_UPDATE_USER 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ปรับปรุง"
               Height          =   375
               Left            =   5700
               TabIndex        =   81
               Top             =   2850
               Width           =   735
            End
            Begin VB.Label lblF143_AUTH_SECTION 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยผู้จัดทำ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1260
               TabIndex        =   73
               Top             =   2220
               Width           =   900
            End
            Begin VB.Label lblF143_INFORM 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เรียน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1140
               TabIndex        =   53
               Top             =   1050
               Width           =   1095
            End
            Begin VB.Label lblF143_SUBJECT 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เรื่อง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1110
               TabIndex        =   51
               Top             =   660
               Width           =   1095
            End
            Begin VB.Label Label31 
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   10320
               TabIndex        =   72
               Top             =   1800
               Width           =   495
            End
            Begin VB.Label Label30 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รวมเป็นเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8130
               TabIndex        =   70
               Top             =   1800
               Width           =   855
            End
            Begin VB.Label Label29 
               BackStyle       =   0  'Transparent
               Caption         =   "วัน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   10320
               TabIndex        =   63
               Top             =   1440
               Width           =   495
            End
            Begin VB.Label lblTotalDay 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "รวม"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   8655
               TabIndex        =   61
               Top             =   1440
               Width           =   285
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ถึงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   4
               Left            =   5175
               TabIndex        =   67
               Top             =   1800
               Width           =   495
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตั้งแต่วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   3
               Left            =   1485
               TabIndex        =   64
               Top             =   1800
               Width           =   720
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ส่งมอบงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Index           =   2
               Left            =   1155
               TabIndex        =   55
               Top             =   1440
               Width           =   1050
            End
            Begin VB.Label lblF143_NO 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เอกสารเลขที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1110
               TabIndex        =   105
               Top             =   240
               Width           =   1095
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   1
               Left            =   5040
               TabIndex        =   106
               Top             =   270
               Width           =   615
            End
            Begin VB.Label lblF143_FINE_PERDAY 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปรับเป็นรายวัน วันละ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   4185
               TabIndex        =   58
               Top             =   1440
               Width           =   1500
            End
            Begin VB.Label Label20 
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   8190
               TabIndex        =   60
               Top             =   1440
               Width           =   495
            End
            Begin VB.Label lblF143_AUTH_TEL 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "โทร"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   4590
               TabIndex        =   75
               Top             =   2220
               Width           =   1095
            End
         End
         Begin VB.Shape shpFra2 
            Height          =   4575
            Left            =   0
            Top             =   5000
            Width           =   11655
         End
      End
      Begin VB.Frame pnlF140 
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         Height          =   3885
         Left            =   150
         TabIndex        =   24
         Top             =   2670
         Width           =   11295
         Begin VB.CommandButton cmdSave 
            Caption         =   "บันทึก"
            Height          =   300
            Index           =   0
            Left            =   8940
            TabIndex        =   101
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิก"
            Height          =   300
            Index           =   0
            Left            =   10080
            TabIndex        =   102
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่ม"
            Height          =   300
            Index           =   0
            Left            =   120
            TabIndex        =   97
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdPrint 
            Caption         =   "พิมพ์"
            Height          =   300
            Index           =   0
            Left            =   4680
            TabIndex        =   100
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบ"
            Height          =   300
            Index           =   0
            Left            =   2400
            TabIndex        =   99
            Top             =   3450
            Width           =   1100
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไข"
            Height          =   300
            Index           =   0
            Left            =   1260
            TabIndex        =   98
            Top             =   3450
            Width           =   1100
         End
         Begin VB.Frame fraF140 
            BackColor       =   &H00E8EFE0&
            Height          =   3255
            Left            =   120
            TabIndex        =   25
            Top             =   90
            Width           =   11055
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Index           =   0
               Left            =   6885
               Style           =   1  'Graphical
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   210
               Width           =   315
            End
            Begin EMS.SmartTextBox txtF140_NO 
               Height          =   315
               Left            =   2280
               TabIndex        =   27
               Top             =   210
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Left            =   5760
               TabIndex        =   29
               Top             =   210
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtF140_CONTRACT_NO 
               Height          =   315
               Left            =   2280
               TabIndex        =   36
               Top             =   1380
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF140_FINE_PERDAY 
               Height          =   315
               Left            =   5760
               TabIndex        =   38
               Top             =   1380
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtF140_PAY_AT 
               Height          =   315
               Left            =   2280
               TabIndex        =   41
               Top             =   1770
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF140_AUTH_TEL 
               Height          =   315
               Left            =   5760
               TabIndex        =   45
               Top             =   2160
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF140_SUBJECT 
               Height          =   315
               Left            =   2280
               TabIndex        =   32
               Top             =   600
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF140_INFORM 
               Height          =   315
               Left            =   2280
               TabIndex        =   34
               Top             =   990
               Width           =   7935
               _ExtentX        =   13996
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF140_AUTH_SECTION 
               Height          =   315
               Left            =   2280
               TabIndex        =   43
               Top             =   2160
               Width           =   2295
               _ExtentX        =   4048
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtF140_UPDATE_DATETIME 
               Height          =   315
               Left            =   9270
               TabIndex        =   96
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1605
               _ExtentX        =   2831
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin EMS.SmartTextBox txtF140_UPDATE_USER 
               Height          =   315
               Left            =   6510
               TabIndex        =   94
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1620
               _ExtentX        =   2858
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin EMS.SmartTextBox txtF140_CREATE_DATETIME 
               Height          =   315
               Left            =   3390
               TabIndex        =   92
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1605
               _ExtentX        =   2831
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin EMS.SmartTextBox txtF140_CREATE_USER 
               Height          =   315
               Left            =   780
               TabIndex        =   47
               TabStop         =   0   'False
               Top             =   2820
               Width           =   1620
               _ExtentX        =   2858
               _ExtentY        =   556
               BorderWidth     =   0
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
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
            Begin VB.Label lblCreater 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้สร้าง"
               Height          =   255
               Left            =   180
               TabIndex        =   46
               Top             =   2850
               Width           =   495
            End
            Begin VB.Label lblF140_CREATE_DATE 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สร้าง"
               Height          =   375
               Left            =   2520
               TabIndex        =   91
               Top             =   2850
               Width           =   735
            End
            Begin VB.Label lblUpdateDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ปรับปรุง"
               Height          =   375
               Left            =   8190
               TabIndex        =   95
               Top             =   2850
               Width           =   975
            End
            Begin VB.Label lblUpdater 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ปรับปรุง"
               Height          =   375
               Left            =   5700
               TabIndex        =   93
               Top             =   2850
               Width           =   735
            End
            Begin VB.Label lblF140_AUTH_SECTION 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยผู้จัดทำ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1260
               TabIndex        =   42
               Top             =   2220
               Width           =   900
            End
            Begin VB.Label lblF140_INFORM 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เรียน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1080
               TabIndex        =   33
               Top             =   1050
               Width           =   1095
            End
            Begin VB.Label lblF140_SUBJECT 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เรื่อง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1080
               TabIndex        =   31
               Top             =   660
               Width           =   1095
            End
            Begin VB.Label lblF140_AUTH_TEL 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "โทร"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   4560
               TabIndex        =   44
               Top             =   2220
               Width           =   1095
            End
            Begin VB.Label lblF140_PAY_AT 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ชำระ ณ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   1080
               TabIndex        =   40
               Top             =   1830
               Width           =   1095
            End
            Begin VB.Label Label14 
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   8130
               TabIndex        =   39
               Top             =   1410
               Width           =   495
            End
            Begin VB.Label lblF140_FINE_PERDAY 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ปรับวันละ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   4560
               TabIndex        =   37
               Top             =   1410
               Width           =   1095
            End
            Begin VB.Label lblF140_CONTRACT_NO 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปรับตามข้อกำหนดในสัญญาข้อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   75
               TabIndex        =   35
               Top             =   1410
               Width           =   2100
            End
            Begin VB.Label lblDate 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   0
               Left            =   5040
               TabIndex        =   28
               Top             =   270
               Width           =   615
            End
            Begin VB.Label lblF140_NO 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เอกสารเลขที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1080
               TabIndex        =   26
               Top             =   240
               Width           =   1095
            End
         End
         Begin VB.Shape shpFra4 
            Height          =   4575
            Left            =   0
            Top             =   5000
            Width           =   11655
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10560
      TabIndex        =   0
      Top             =   6690
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS748"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS748"
Private Const FORM_TITLE = "ข้อมูลการปรับ"
Private Const SCREEN_ID = "EMSS748"

Private Const SUPPLIER_TYPE_S As String = "S"
Private Const SUPPLIER_TYPE_C As String = "C"

Private Const MSK_DATE_ID_F140_DATE As Integer = 0
Private Const MSK_DATE_ID_F143_DATE As Integer = 1
Private Const MSK_DATE_ID_F143_CONSIGN_DATE As Integer = 2
Private Const MSK_DATE_ID_F143_FINE_START_DATE As Integer = 3
Private Const MSK_DATE_ID_F143_FINE_END_DATE As Integer = 4

Private Const CONST_DEFAULT_SUBJECT_F140 = "แจ้งการปรับกรณีผิดสัญญาซื้อขาย/ใบสั่งซื้อ"
Private Const CONST_DEFAULT_SUBJECT_F143 = "แจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง"

Public Event Update(pFINE_FLAG As String, pFINE_AMOUNT As String, pFINE_REMARK As String, pF140_ID As String, pF140_NO As String, pF140_DATE As String, pF143_ID As String, pF143_NO As String, pF143_DATE As String)

Private Type T_F140
   F140_ID As String
   F128_ID As String
   Org_ID As String
   BUDGET_TYPE As String
   F140_NO As String
   F140_DATE As String
   Subject As String
   Inform As String
   CONTRACT_NO As String
   FINE_PERDAY As String
   PAY_AT As String
   AUTH_SECTION As String
   AUTH_TEL As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
End Type

Private Type T_F143
   F143_ID As String
   F128_ID As String
   Org_ID As String
   BUDGET_TYPE As String
   F143_NO As String
   F143_DATE As String
   Subject As String
   Inform As String
   CONSIGN_DATE As String
   FINE_PERDAY As String
   FINE_START_DATE As String
   FINE_END_DATE As String
   AUTH_SECTION As String
   AUTH_TEL As String
   CREATE_USER As String
   CREATE_DATETIME As String
   UPDATE_USER As String
   UPDATE_DATETIME As String
End Type

Private mF128_ID As String
Private mORG_ID As String
Private mBUDGET_TYPE As String
Private mSUPPLIER_ID As String
Private mMOF_DOC_DATE As String

Private mF140 As T_F140
Private mF143 As T_F143
Private mSUPPLIER_TYPE As String
Private mFINE_REMARK As String
Private mFINE_AMOUNT As String
Private mFINE_DAY As Long

Private mModeF140 As Enum_ScrMode
Private mModeF143 As Enum_ScrMode

Public Function Init(pF128_ID As String, pORG_ID As String, pBUDGET_TYPE As String _
                                    , pSUPPLIER_ID As String, pF140_ID As String, pF143_ID As String _
                                    , pF1281_NO As String, pF1281_DATE As String, pF101_NO As String, pF101_DATE As String _
                                    , pF128_NO As String, pF128_DATE As String, pEXPIRE_DATE As String, pSUPPLIER_NAME As String, pFINE_REMARK As String _
                                    , pMOF_DOC_DATE As String) As Boolean
On Error GoTo ErrHandle
   
   mF128_ID = pF128_ID
   mORG_ID = pORG_ID
   mBUDGET_TYPE = pBUDGET_TYPE
   mSUPPLIER_ID = pSUPPLIER_ID
   mMOF_DOC_DATE = pMOF_DOC_DATE
     
   txtF140_NO.maxLength = 20
   txtF140_SUBJECT.maxLength = 100
   txtF140_INFORM.maxLength = 100
   txtF140_CONTRACT_NO.maxLength = 20
   txtF140_PAY_AT.maxLength = 100
   txtF140_AUTH_SECTION.maxLength = 100
   txtF140_AUTH_TEL.maxLength = 100
   
   txtF143_NO.maxLength = 20
   txtF143_SUBJECT.maxLength = 100
   txtF143_INFORM.maxLength = 100
   txtF143_AUTH_SECTION.maxLength = 100
   txtF143_AUTH_TEL.maxLength = 100
   
   txtF1281_NO.Text = pF128_NO
   If pF1281_DATE <> "" Then
      mskF1281_DATE.Text = ThaiDate(pF1281_DATE)
   Else
      mskF1281_DATE.Text = gConstMskDate
   End If
   
   txtF101_NO.Text = pF101_NO
   If pF101_DATE <> "" Then
      mskF101_DATE.Text = ThaiDate(pF101_DATE)
   Else
      mskF101_DATE.Text = gConstMskDate
   End If
   
   txtF128_NO.Text = pF128_NO
   If pF128_DATE <> "" Then
      mskF128_DATE.Text = ThaiDate(pF128_DATE)
   Else
      mskF128_DATE.Text = gConstMskDate
   End If
   
   If pEXPIRE_DATE <> "" Then
      mskEXPIRE_DATE.Text = ThaiDate(pEXPIRE_DATE)
   Else
      mskEXPIRE_DATE.Text = gConstMskDate
   End If
   
   txtSUPPLIER_NAME.Text = pSUPPLIER_NAME
   txtFINE_REMARK.Text = pFINE_REMARK
   mFINE_REMARK = pFINE_REMARK
   
   mModeF140 = Initial
   mModeF143 = Initial
   
   Call ClearF140(mF140)
   If pF140_ID <> "" Then
      If Not GetF140(pF140_ID, mF140) Then Exit Function
   End If
   Call FillF140(mF140)
   Call SetModeF140(Initial)
   
   Call ClearF143(mF143)
   If pF143_ID <> "" Then
      If Not GetF143(pF143_ID, mF143) Then Exit Function
   End If
   Call FillF143(mF143)
   Call SetModeF143(Initial)
   
   Init = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function






'*********************************************************
' Functions handle F140 data and UI
'*********************************************************

Private Sub ClearF140(pF140 As T_F140)
   pF140.F140_ID = ""
   pF140.F128_ID = ""
   pF140.Org_ID = ""
   pF140.BUDGET_TYPE = ""
   pF140.F140_NO = ""
   pF140.F140_DATE = ""
   pF140.Subject = ""
   pF140.Inform = ""
   pF140.CONTRACT_NO = ""
   pF140.FINE_PERDAY = ""
   pF140.PAY_AT = ""
   pF140.AUTH_SECTION = ""
   pF140.AUTH_TEL = ""
   pF140.CREATE_USER = ""
   pF140.CREATE_DATETIME = ""
   pF140.UPDATE_USER = ""
   pF140.UPDATE_DATETIME = ""
End Sub

Private Function GetF140(pF140_ID As String, pF140 As T_F140) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F140_ID", pF140_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E7_GetF140", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pF140.F140_ID = gSASc.SASDGetValue(pSASD_Out, "F140_ID")
   pF140.F128_ID = gSASc.SASDGetValue(pSASD_Out, "F128_ID")
   pF140.Org_ID = gSASc.SASDGetValue(pSASD_Out, "ORG_ID")
   pF140.BUDGET_TYPE = gSASc.SASDGetValue(pSASD_Out, "BUDGET_TYPE")
   pF140.F140_NO = gSASc.SASDGetValue(pSASD_Out, "F140_NO")
   pF140.F140_DATE = gSASc.SASDGetValue(pSASD_Out, "F140_DATE")
   pF140.Subject = gSASc.SASDGetValue(pSASD_Out, "SUBJECT")
   pF140.Inform = gSASc.SASDGetValue(pSASD_Out, "INFORM")
   pF140.CONTRACT_NO = gSASc.SASDGetValue(pSASD_Out, "CONTRACT_NO")
   pF140.FINE_PERDAY = gSASc.SASDGetValue(pSASD_Out, "FINE_PERDAY")
   pF140.PAY_AT = gSASc.SASDGetValue(pSASD_Out, "PAY_AT")
   pF140.AUTH_SECTION = gSASc.SASDGetValue(pSASD_Out, "AUTH_SECTION")
   pF140.AUTH_TEL = gSASc.SASDGetValue(pSASD_Out, "AUTH_TEL")
   pF140.CREATE_USER = gSASc.SASDGetValue(pSASD_Out, "CREATE_USER")
   pF140.CREATE_DATETIME = gSASc.SASDGetValue(pSASD_Out, "CREATE_DATETIME")
   pF140.UPDATE_USER = gSASc.SASDGetValue(pSASD_Out, "UPDATE_USER")
   pF140.UPDATE_DATETIME = gSASc.SASDGetValue(pSASD_Out, "UPDATE_DATETIME")
   
   mSUPPLIER_TYPE = gSASc.SASDGetValue(pSASD_Out, "SUPPLIER_TYPE")
   mFINE_REMARK = gSASc.SASDGetValue(pSASD_Out, "FINE_REMARK")

   GetF140 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadF140")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function InsertF140(pF140 As T_F140, pSUPPLIER_TYPE As String, pFINE_REMARK As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F128_ID", pF140.F128_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "ORG_ID", pF140.Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", pF140.BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUPPLIER_TYPE", pSUPPLIER_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F140_NO", pF140.F140_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F140_DATE", pF140.F140_DATE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUBJECT", pF140.Subject) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "INFORM", pF140.Inform) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "CONTRACT_NO", pF140.CONTRACT_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_PERDAY", pF140.FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "PAY_AT", pF140.PAY_AT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_SECTION", pF140.AUTH_SECTION) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_TEL", pF140.AUTH_TEL) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_REMARK", pFINE_REMARK) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E7_InsF140", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pF140.F140_ID = gSASc.SASDGetValue(pSASD_Out, "F140_ID")

   InsertF140 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertF140")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function UpdateF140(pF140 As T_F140, pSUPPLIER_TYPE As String, pFINE_REMARK As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F140_ID", pF140.F140_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F128_ID", pF140.F128_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "ORG_ID", pF140.Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", pF140.BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUPPLIER_TYPE", pSUPPLIER_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F140_NO", pF140.F140_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F140_DATE", pF140.F140_DATE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUBJECT", pF140.Subject) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "INFORM", pF140.Inform) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "CONTRACT_NO", pF140.CONTRACT_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_PERDAY", pF140.FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "PAY_AT", pF140.PAY_AT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_SECTION", pF140.AUTH_SECTION) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_TEL", pF140.AUTH_TEL) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_REMARK", pFINE_REMARK) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E7_UpdF140", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   UpdateF140 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF140")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function DeleteF140(pF140 As T_F140) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F140_ID", pF140.F140_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F128_ID", pF140.F128_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E7_DelF140", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   DeleteF140 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF140")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Sub FillF140(pF140 As T_F140)
   txtF140_NO.Text = pF140.F140_NO
   
   If pF140.F140_DATE <> "" Then
      mskDate(MSK_DATE_ID_F140_DATE).Text = ThaiDate(pF140.F140_DATE)
   Else
      mskDate(MSK_DATE_ID_F140_DATE).Text = gConstMskDate
   End If
   
   txtF140_SUBJECT.Text = pF140.Subject
   txtF140_INFORM.Text = pF140.Inform
   txtF140_CONTRACT_NO.Text = pF140.CONTRACT_NO
   txtF140_FINE_PERDAY.Text = Format_Number(pF140.FINE_PERDAY, 2, True)
   txtF140_PAY_AT.Text = pF140.PAY_AT
   txtF140_AUTH_SECTION.Text = pF140.AUTH_SECTION
   txtF140_AUTH_TEL.Text = pF140.AUTH_TEL
   
   txtF140_CREATE_USER.Text = pF140.CREATE_USER
   txtF140_CREATE_DATETIME.Text = ""
   If pF140.CREATE_DATETIME <> "" Then
      txtF140_CREATE_DATETIME.Text = ThaiDate(pF140.CREATE_DATETIME)
   End If
   
   txtF140_UPDATE_USER.Text = pF140.UPDATE_USER
   txtF140_UPDATE_DATETIME.Text = ""
   If pF140.UPDATE_DATETIME <> "" Then
      txtF140_UPDATE_DATETIME.Text = ThaiDate(pF140.UPDATE_DATETIME)
   End If
   
   Select Case mSUPPLIER_TYPE
      Case SUPPLIER_TYPE_S
         optSUPPLIER_TYPE(0).value = True
      Case SUPPLIER_TYPE_C
         optSUPPLIER_TYPE(1).value = True
      Case Else
         optSUPPLIER_TYPE(0).value = False
         optSUPPLIER_TYPE(1).value = False
   End Select
   txtFINE_REMARK.Text = mFINE_REMARK
End Sub

Private Function ValidateF140(pF140 As T_F140, pSUPPLIER_TYPE As String, pFINE_REMARK As String) As Boolean
   'SUPPLIER_TYPE
   pSUPPLIER_TYPE = ""
   If optSUPPLIER_TYPE(0).value Then
      pSUPPLIER_TYPE = SUPPLIER_TYPE_S
   ElseIf optSUPPLIER_TYPE(1).value Then
      pSUPPLIER_TYPE = SUPPLIER_TYPE_C
   Else
      Call MsgBox(GetMsg(Missing_Data, "ประเภท ผู้ขาย/ผู้รับจ้าง"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   'FINE_REMARK
   pFINE_REMARK = txtFINE_REMARK.Text
   
   'F140_NO
   If Trim$(txtF140_NO.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblF140_NO.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF140_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   pF140.F140_NO = txtF140_NO.Text
   
   'F140_DATE
   If Not Validate_Date_MaskEd(mskDate(MSK_DATE_ID_F140_DATE), lblDate(MSK_DATE_ID_F140_DATE).Caption, True) Then
      mLock.UnlockUI
      mskDate(MSK_DATE_ID_F140_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   pF140.F140_DATE = DateDMY2YMD(Trim$(mskDate(MSK_DATE_ID_F140_DATE)))
   
   pF140.Subject = txtF140_SUBJECT.Text
   pF140.Inform = txtF140_INFORM.Text
   pF140.CONTRACT_NO = txtF140_CONTRACT_NO.Text
   pF140.FINE_PERDAY = Format_Number(txtF140_FINE_PERDAY.Text, 2, False)
   pF140.PAY_AT = txtF140_PAY_AT.Text
   pF140.AUTH_SECTION = txtF140_AUTH_SECTION.Text
   pF140.AUTH_TEL = txtF140_AUTH_TEL.Text
   
   ValidateF140 = True
BEFORE_EXIT:
End Function

Private Sub SetModeF140(pMode As Enum_ScrMode)
   mModeF140 = pMode
   Select Case pMode
      Case Enum_ScrMode.Initial
         If mModeF143 = Initial Then
            optSUPPLIER_TYPE(0).Enabled = False
            optSUPPLIER_TYPE(1).Enabled = False
            txtFINE_REMARK.Enabled = False
         End If
         txtF140_NO.Enabled = False
         Call SetMskDateEnabled(MSK_DATE_ID_F140_DATE, False)
         txtF140_SUBJECT.Enabled = False
         txtF140_INFORM.Enabled = False
         txtF140_CONTRACT_NO.Enabled = False
         txtF140_FINE_PERDAY.Enabled = False
         txtF140_PAY_AT.Enabled = False
         txtF140_AUTH_SECTION.Enabled = False
         txtF140_AUTH_TEL.Enabled = False
      
         If mF140.F140_ID <> "" Then
            cmdAdd(0).Enabled = False
            cmdEdit(0).Enabled = True And mMOF_DOC_DATE = ""
            cmdDelete(0).Enabled = True And mMOF_DOC_DATE = ""
            cmdPrint(0).Enabled = True
         Else
            cmdAdd(0).Enabled = True And mMOF_DOC_DATE = ""
            cmdEdit(0).Enabled = False
            cmdDelete(0).Enabled = False
            cmdPrint(0).Enabled = False
         End If
         cmdAdd(0).Visible = True
         cmdEdit(0).Visible = True
         cmdDelete(0).Visible = True
         cmdPrint(0).Visible = True
         cmdSave(0).Visible = False
         cmdCancel(0).Visible = False
      
      Case Enum_ScrMode.Add, Enum_ScrMode.Edit
         optSUPPLIER_TYPE(0).Enabled = True
         optSUPPLIER_TYPE(1).Enabled = True
         txtFINE_REMARK.Enabled = True
         
         txtF140_NO.Enabled = True
         Call SetMskDateEnabled(MSK_DATE_ID_F140_DATE, True)
         txtF140_SUBJECT.Enabled = True
         txtF140_INFORM.Enabled = True
         txtF140_CONTRACT_NO.Enabled = True
         txtF140_FINE_PERDAY.Enabled = True
         txtF140_PAY_AT.Enabled = True
         txtF140_AUTH_SECTION.Enabled = True
         txtF140_AUTH_TEL.Enabled = True
      
         cmdAdd(0).Visible = False
         cmdEdit(0).Visible = False
         cmdDelete(0).Visible = False
         cmdPrint(0).Visible = False
         cmdSave(0).Visible = True
         cmdCancel(0).Visible = True
   End Select
End Sub







'*********************************************************
' Functions handle F143 data and UI
'*********************************************************

Private Sub ClearF143(pF143 As T_F143)
   pF143.F143_ID = ""
   pF143.F128_ID = ""
   pF143.Org_ID = ""
   pF143.BUDGET_TYPE = ""
   pF143.F143_NO = ""
   pF143.F143_DATE = ""
   pF143.Subject = ""
   pF143.Inform = ""
   pF143.CONSIGN_DATE = ""
   pF143.FINE_PERDAY = ""
   pF143.FINE_START_DATE = ""
   pF143.FINE_END_DATE = ""
   pF143.AUTH_SECTION = ""
   pF143.AUTH_TEL = ""
   pF143.CREATE_USER = ""
   pF143.CREATE_DATETIME = ""
   pF143.UPDATE_USER = ""
   pF143.UPDATE_DATETIME = ""
End Sub

Private Function GetF143(pF143_ID As String, pF143 As T_F143) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F143_ID", pF143_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E7_GetF143", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pF143.F143_ID = gSASc.SASDGetValue(pSASD_Out, "F143_ID")
   pF143.F128_ID = gSASc.SASDGetValue(pSASD_Out, "F128_ID")
   pF143.Org_ID = gSASc.SASDGetValue(pSASD_Out, "ORG_ID")
   pF143.BUDGET_TYPE = gSASc.SASDGetValue(pSASD_Out, "BUDGET_TYPE")
   pF143.F143_NO = gSASc.SASDGetValue(pSASD_Out, "F143_NO")
   pF143.F143_DATE = gSASc.SASDGetValue(pSASD_Out, "F143_DATE")
   pF143.Subject = gSASc.SASDGetValue(pSASD_Out, "SUBJECT")
   pF143.Inform = gSASc.SASDGetValue(pSASD_Out, "INFORM")
   pF143.CONSIGN_DATE = gSASc.SASDGetValue(pSASD_Out, "CONSIGN_DATE")
   pF143.FINE_PERDAY = gSASc.SASDGetValue(pSASD_Out, "FINE_PERDAY")
   pF143.FINE_START_DATE = gSASc.SASDGetValue(pSASD_Out, "FINE_START_DATE")
   pF143.FINE_END_DATE = gSASc.SASDGetValue(pSASD_Out, "FINE_END_DATE")
   pF143.AUTH_SECTION = gSASc.SASDGetValue(pSASD_Out, "AUTH_SECTION")
   pF143.AUTH_TEL = gSASc.SASDGetValue(pSASD_Out, "AUTH_TEL")
   pF143.CREATE_USER = gSASc.SASDGetValue(pSASD_Out, "CREATE_USER")
   pF143.CREATE_DATETIME = gSASc.SASDGetValue(pSASD_Out, "CREATE_DATETIME")
   pF143.UPDATE_USER = gSASc.SASDGetValue(pSASD_Out, "UPDATE_USER")
   pF143.UPDATE_DATETIME = gSASc.SASDGetValue(pSASD_Out, "UPDATE_DATETIME")

   mSUPPLIER_TYPE = gSASc.SASDGetValue(pSASD_Out, "SUPPLIER_TYPE")
   mFINE_REMARK = gSASc.SASDGetValue(pSASD_Out, "FINE_REMARK")

   GetF143 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetF143")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function InsertF143(pF143 As T_F143, pSUPPLIER_TYPE As String, pFINE_REMARK As String, lFINE_DAY As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F128_ID", pF143.F128_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "ORG_ID", pF143.Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", pF143.BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUPPLIER_TYPE", pSUPPLIER_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F143_NO", pF143.F143_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F143_DATE", pF143.F143_DATE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUBJECT", pF143.Subject) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "INFORM", pF143.Inform) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "CONSIGN_DATE", pF143.CONSIGN_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_PERDAY", pF143.FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_START_DATE", pF143.FINE_START_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_END_DATE", pF143.FINE_END_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_DAY", CStr(lFINE_DAY)) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_SECTION", pF143.AUTH_SECTION) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_TEL", pF143.AUTH_TEL) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_REMARK", pFINE_REMARK) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E7_InsF143", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   pF143.F143_ID = gSASc.SASDGetValue(pSASD_Out, "F143_ID")

   InsertF143 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertF143")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function UpdateF143(pF143 As T_F143, pSUPPLIER_TYPE As String, pFINE_REMARK As String, lFINE_DAY As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F143_ID", pF143.F143_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F128_ID", pF143.F128_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "ORG_ID", pF143.Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "BUDGET_TYPE", pF143.BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUPPLIER_TYPE", pSUPPLIER_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F143_NO", pF143.F143_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F143_DATE", pF143.F143_DATE) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "SUBJECT", pF143.Subject) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "INFORM", pF143.Inform) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "CONSIGN_DATE", pF143.CONSIGN_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_PERDAY", pF143.FINE_PERDAY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_START_DATE", pF143.FINE_START_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_END_DATE", pF143.FINE_END_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_DAY", CStr(lFINE_DAY)) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_SECTION", pF143.AUTH_SECTION) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "AUTH_TEL", pF143.AUTH_TEL) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "FINE_REMARK", pFINE_REMARK) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E7_UpdF143", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT

   UpdateF143 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF143")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function DeleteF143(pF143 As T_F143) As Boolean
On Error GoTo ErrHandle
Dim pSASD_In As Long
Dim pSASD_Out As Long

   pSASD_In = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD_In) Then
      GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F143_ID", pF143.F143_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD_In, "F128_ID", pF143.F128_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E7_DelF143", pSASD_In, pSASD_Out, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSASc, pSASD_Out) Then GoTo BEFORE_EXIT
   
   DeleteF143 = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_In <> 0 Then Call gSASc.SASDFree(pSASD_In)
   If pSASD_Out <> 0 Then Call gSASc.SASDFree(pSASD_Out)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteF143")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Sub FillF143(pF143 As T_F143)
   txtF143_NO.Text = pF143.F143_NO
   
   If pF143.F143_DATE <> "" Then
      mskDate(MSK_DATE_ID_F143_DATE).Text = ThaiDate(pF143.F143_DATE)
   Else
      mskDate(MSK_DATE_ID_F143_DATE).Text = gConstMskDate
   End If
   
   txtF143_SUBJECT.Text = pF143.Subject
   txtF143_INFORM.Text = pF143.Inform
   
   If pF143.CONSIGN_DATE <> "" Then
      mskDate(MSK_DATE_ID_F143_CONSIGN_DATE).Text = ThaiDate(pF143.CONSIGN_DATE)
   Else
      mskDate(MSK_DATE_ID_F143_CONSIGN_DATE).Text = gConstMskDate
   End If
   
   txtF143_FINE_PERDAY.Text = Format_Number(pF143.FINE_PERDAY, 2, True)
   
   If pF143.FINE_START_DATE <> "" Then
      mskDate(MSK_DATE_ID_F143_FINE_START_DATE).Text = ThaiDate(pF143.FINE_START_DATE)
   Else
      mskDate(MSK_DATE_ID_F143_FINE_START_DATE).Text = gConstMskDate
   End If
   
   If pF143.FINE_END_DATE <> "" Then
      mskDate(MSK_DATE_ID_F143_FINE_END_DATE).Text = ThaiDate(pF143.FINE_END_DATE)
   Else
      mskDate(MSK_DATE_ID_F143_FINE_END_DATE).Text = gConstMskDate
   End If
   
   txtF143_AUTH_SECTION.Text = pF143.AUTH_SECTION
   txtF143_AUTH_TEL.Text = pF143.AUTH_TEL

   txtF143_CREATE_USER.Text = pF143.CREATE_USER
   txtF143_CREATE_DATETIME.Text = ""
   If pF143.CREATE_DATETIME <> "" Then
      txtF143_CREATE_DATETIME.Text = ThaiDate(pF143.CREATE_DATETIME)
   End If
   
   txtF143_UPDATE_USER.Text = pF143.UPDATE_USER
   txtF143_UPDATE_DATETIME.Text = ""
   If pF143.UPDATE_DATETIME <> "" Then
      txtF143_UPDATE_DATETIME.Text = ThaiDate(pF143.UPDATE_DATETIME)
   End If
   
   Select Case mSUPPLIER_TYPE
      Case SUPPLIER_TYPE_S
         optSUPPLIER_TYPE(0).value = True
      Case SUPPLIER_TYPE_C
         optSUPPLIER_TYPE(1).value = True
      Case Else
         optSUPPLIER_TYPE(0).value = False
         optSUPPLIER_TYPE(1).value = False
   End Select
   txtFINE_REMARK.Text = mFINE_REMARK
   
   Call RefreshFineAmount
End Sub

Private Function ValidateF143(pF143 As T_F143, pSUPPLIER_TYPE As String, pFINE_REMARK As String, lFINE_DAY As Long) As Boolean
   'SUPPLIER_TYPE
   pSUPPLIER_TYPE = ""
   If optSUPPLIER_TYPE(0).value Then
      pSUPPLIER_TYPE = SUPPLIER_TYPE_S
   ElseIf optSUPPLIER_TYPE(1).value Then
      pSUPPLIER_TYPE = SUPPLIER_TYPE_C
   Else
      Call MsgBox(GetMsg(Missing_Data, "ประเภท ผู้ขาย/ผู้รับจ้าง"), vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   'FINE_REMARK
   pFINE_REMARK = txtFINE_REMARK.Text
   
   'F143_NO
   If Trim$(txtF143_NO.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblF143_NO.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF143_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   pF143.F143_NO = txtF143_NO.Text
   
   'F143_DATE
   If Not Validate_Date_MaskEd(mskDate(MSK_DATE_ID_F143_DATE), lblDate(MSK_DATE_ID_F143_DATE).Caption, True) Then
      mLock.UnlockUI
      mskDate(MSK_DATE_ID_F143_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   pF143.F143_DATE = DateDMY2YMD(Trim$(mskDate(MSK_DATE_ID_F143_DATE)))
   
   'CONSIGN_DATE
   If Not Validate_Date_MaskEd(mskDate(MSK_DATE_ID_F143_CONSIGN_DATE), lblDate(MSK_DATE_ID_F143_CONSIGN_DATE).Caption, True) Then
      mLock.UnlockUI
      mskDate(MSK_DATE_ID_F143_CONSIGN_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   pF143.CONSIGN_DATE = DateDMY2YMD(Trim$(mskDate(MSK_DATE_ID_F143_CONSIGN_DATE)))
   
   'FINE_START_DATE
   If Not Validate_Date(mskDate(MSK_DATE_ID_F143_FINE_START_DATE).Text, True, , lblDate(MSK_DATE_ID_F143_FINE_START_DATE).Caption, True, False) Then
      mLock.UnlockUI
      mskDate(MSK_DATE_ID_F143_FINE_START_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   pF143.FINE_START_DATE = DateDMY2YMD(Trim$(mskDate(MSK_DATE_ID_F143_FINE_START_DATE)))
   
   'FINE_END_DATE
   If Not Validate_Date(mskDate(MSK_DATE_ID_F143_FINE_END_DATE).Text, True, , lblDate(MSK_DATE_ID_F143_FINE_END_DATE).Caption, True, False) Then
      mLock.UnlockUI
      mskDate(MSK_DATE_ID_F143_FINE_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   pF143.FINE_END_DATE = DateDMY2YMD(Trim$(mskDate(MSK_DATE_ID_F143_FINE_END_DATE)))
   
   If pF143.FINE_END_DATE <> "" And pF143.FINE_START_DATE <> "" Then
      If pF143.FINE_END_DATE < pF143.FINE_START_DATE Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่ปรับ", " ข้อมูลปรับตั้งแต่วันที่ ต้องน้อยกว่าหรือเท่ากับ วันที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(MSK_DATE_ID_F143_FINE_START_DATE).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   lFINE_DAY = mFINE_DAY
   
   pF143.Subject = txtF143_SUBJECT.Text
   pF143.Inform = txtF143_INFORM.Text
   pF143.FINE_PERDAY = Format_Number(txtF143_FINE_PERDAY.Text, 2, False)
   pF143.AUTH_SECTION = txtF143_AUTH_SECTION.Text
   pF143.AUTH_TEL = txtF143_AUTH_TEL.Text
   
   ValidateF143 = True
BEFORE_EXIT:
End Function

Private Sub SetModeF143(pMode As Enum_ScrMode)
   mModeF143 = pMode
   Select Case pMode
      Case Enum_ScrMode.Initial
         If mModeF140 = Initial Then
            optSUPPLIER_TYPE(0).Enabled = False
            optSUPPLIER_TYPE(1).Enabled = False
            txtFINE_REMARK.Enabled = False
         End If
         txtF143_NO.Enabled = False
         Call SetMskDateEnabled(MSK_DATE_ID_F143_DATE, False)
         cmdDate(MSK_DATE_ID_F143_DATE).Enabled = False
         txtF143_SUBJECT.Enabled = False
         txtF143_INFORM.Enabled = False
         Call SetMskDateEnabled(MSK_DATE_ID_F143_CONSIGN_DATE, False)
         txtF143_FINE_PERDAY.Enabled = False
         Call SetMskDateEnabled(MSK_DATE_ID_F143_FINE_START_DATE, False)
         Call SetMskDateEnabled(MSK_DATE_ID_F143_FINE_END_DATE, False)
         txtF143_AUTH_SECTION.Enabled = False
         txtF143_AUTH_TEL.Enabled = False
      
         If mF143.F143_ID <> "" Then
            cmdAdd(1).Enabled = False
            cmdEdit(1).Enabled = True And mMOF_DOC_DATE = ""
            cmdDelete(1).Enabled = True And mMOF_DOC_DATE = ""
            cmdPrint(1).Enabled = True
         Else
            cmdAdd(1).Enabled = True And mMOF_DOC_DATE = ""
            cmdEdit(1).Enabled = False
            cmdDelete(1).Enabled = False
            cmdPrint(1).Enabled = False
         End If
         cmdAdd(1).Visible = True
         cmdEdit(1).Visible = True
         cmdDelete(1).Visible = True
         cmdPrint(1).Visible = True
         cmdSave(1).Visible = False
         cmdCancel(1).Visible = False
      
      Case Enum_ScrMode.Add, Enum_ScrMode.Edit
         optSUPPLIER_TYPE(0).Enabled = True
         optSUPPLIER_TYPE(1).Enabled = True
         txtFINE_REMARK.Enabled = True

         txtF143_NO.Enabled = True
         Call SetMskDateEnabled(MSK_DATE_ID_F143_DATE, True)
         txtF143_SUBJECT.Enabled = True
         txtF143_INFORM.Enabled = True
         Call SetMskDateEnabled(MSK_DATE_ID_F143_CONSIGN_DATE, True)
         txtF143_FINE_PERDAY.Enabled = True
         Call SetMskDateEnabled(MSK_DATE_ID_F143_FINE_START_DATE, True)
         Call SetMskDateEnabled(MSK_DATE_ID_F143_FINE_END_DATE, True)
         txtF143_AUTH_SECTION.Enabled = True
         txtF143_AUTH_TEL.Enabled = True
      
         cmdAdd(1).Visible = False
         cmdEdit(1).Visible = False
         cmdDelete(1).Visible = False
         cmdPrint(1).Visible = False
         cmdSave(1).Visible = True
         cmdCancel(1).Visible = True
   End Select
End Sub









'*********************************************************
' Util
'*********************************************************

Private Sub SetMskDateEnabled(ByVal pId As Integer, ByVal pEnabled As Boolean)
   mskDate(pId).Enabled = pEnabled
   cmdDate(pId).Enabled = pEnabled
   If pEnabled Then
      mskDate(pId).BackColor = &HFFFFFF
   Else
      mskDate(pId).BackColor = &HE0E0E0
   End If
End Sub

Private Sub RefreshFineAmount()
   Dim pFINE_START_DATE As Date
   Dim pFINE_END_DATE As Date
   Dim pFINE_PERDAY As Double
   mFINE_AMOUNT = ""
   mFINE_DAY = 0
   If Validate_Date(mskDate(MSK_DATE_ID_F143_FINE_START_DATE), True, pFINE_START_DATE, , False, False) And Validate_Date(mskDate(MSK_DATE_ID_F143_FINE_END_DATE), True, pFINE_END_DATE, , False, False) Then
      mFINE_DAY = pFINE_END_DATE - pFINE_START_DATE
      If mFINE_DAY >= 0 Then
         mFINE_DAY = mFINE_DAY + 1
      End If
      If Len(txtF143_FINE_PERDAY.Text) > 0 Then
         pFINE_PERDAY = CDbl(txtF143_FINE_PERDAY.Text)
         mFINE_AMOUNT = pFINE_PERDAY * mFINE_DAY
      End If
      txtFINE_DAY.Text = CStr(mFINE_DAY)
   Else
      txtFINE_DAY.Text = ""
   End If
   If Len(mFINE_AMOUNT) > 0 Then
      txtFINE_AMOUNT.Text = Format_Number(mFINE_AMOUNT, 2, True)
   Else
      txtFINE_AMOUNT.Text = ""
   End If
End Sub








'*********************************************************
' Event Handler
'*********************************************************

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
If Not mLock.lockUI Then Exit Sub
Dim pFINE_FLAG As String

   If mF140.F140_ID <> "" Or mF143.F143_ID <> "" Then
      pFINE_FLAG = "Y"
   Else
      pFINE_FLAG = "N"
   End If

   RaiseEvent Update(pFINE_FLAG, mFINE_AMOUNT, mFINE_REMARK, mF140.F140_ID, mF140.F140_NO, mF140.F140_DATE, mF143.F143_ID, mF143.F143_NO, mF143.F143_DATE)
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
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
   Resume BEFORE_EXIT
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

    Dim i As Integer
    
    Set mLock = New clsLockUI
    Call mLock.Init(Me)
    Call InitForm_Style(Me)
    
    For i = 0 To cmdDate.count - 1
       cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
    
    'Tab
    SmartTab1.AddMenu ("แบบแจ้งการปรับตามสัญญาซื้อขาย/ใบสั่งซื้อ")
    SmartTab1.AddMenu ("แบบการแจ้งสงวนสิทธิ์การเรียกค่าปรับตามสัญญาจ้าง/ใบสั่งจ้าง")
    SmartTab1.ShowMenu
    SmartTab1.Selected(0) = True
    pnlF140.BackColor = COLOR_TAB_PANEL
    pnlF143.BackColor = COLOR_TAB_PANEL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle

   Select Case index
      Case 0
         pnlF140.Visible = True
         pnlF143.Visible = False
      Case 1
         pnlF140.Visible = False
         pnlF143.Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then Exit Sub

   Call modCalendar.ClickCalendar(mskDate(index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub txtF143_FINE_PERDAY_Change()
On Error GoTo ErrHandle
   Call RefreshFineAmount
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF143_FINE_PERDAY_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   Select Case index
      Case MSK_DATE_ID_F143_FINE_START_DATE, MSK_DATE_ID_F143_FINE_END_DATE
         Call RefreshFineAmount
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdAdd_Click(index As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then Exit Sub

   Select Case index
      Case 0
         Call SetModeF140(Add)
         mLock.UnlockUI
         txtF140_SUBJECT.Text = CONST_DEFAULT_SUBJECT_F140
         txtF140_NO.SetFocus
      Case 1
         Call SetModeF143(Add)
         mLock.UnlockUI
         txtF143_SUBJECT.Text = CONST_DEFAULT_SUBJECT_F143
         If CDbl(txtF140_FINE_PERDAY.Text) <> 0 Then
            txtF143_FINE_PERDAY.Text = txtF140_FINE_PERDAY.Text
         End If
         txtF143_NO.SetFocus
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdEdit_Click(index As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then Exit Sub
   
   Select Case index
      Case 0
         Call SetModeF140(Edit)
         mLock.UnlockUI
         txtF140_NO.SetFocus
      Case 1
         Call SetModeF143(Edit)
         mLock.UnlockUI
         txtF143_NO.SetFocus
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdCancel_Click(index As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then Exit Sub
   
   Select Case index
      Case 0
         Call FillF140(mF140)
         Call SetModeF140(Initial)
      Case 1
         Call FillF143(mF143)
         Call SetModeF143(Initial)
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdSave_Click(index As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then Exit Sub
Dim pF140 As T_F140
Dim pF143 As T_F143
Dim pSUPPLIER_TYPE As String
Dim pFINE_REMARK As String
Dim lFINE_DAY As Long
   
   Select Case index
      Case 0
         If Not ValidateF140(pF140, pSUPPLIER_TYPE, pFINE_REMARK) Then GoTo BEFORE_EXIT
         If mF140.F140_ID <> "" Then
            pF140.F140_ID = mF140.F140_ID
            pF140.F128_ID = mF140.F128_ID
            pF140.Org_ID = mF140.Org_ID
            pF140.BUDGET_TYPE = mF140.BUDGET_TYPE
            If Not UpdateF140(pF140, pSUPPLIER_TYPE, pFINE_REMARK) Then GoTo BEFORE_EXIT
         Else
            pF140.F128_ID = mF128_ID
            pF140.Org_ID = mORG_ID
            pF140.BUDGET_TYPE = mBUDGET_TYPE
            If Not InsertF140(pF140, pSUPPLIER_TYPE, pFINE_REMARK) Then GoTo BEFORE_EXIT
         End If
         If Not GetF140(pF140.F140_ID, mF140) Then GoTo BEFORE_EXIT
         Call FillF140(mF140)
         Call SetModeF140(Initial)
         
      Case 1
         If Not ValidateF143(pF143, pSUPPLIER_TYPE, pFINE_REMARK, lFINE_DAY) Then GoTo BEFORE_EXIT
         If mF143.F143_ID <> "" Then
            pF143.F143_ID = mF143.F143_ID
            pF143.F128_ID = mF143.F128_ID
            pF143.Org_ID = mF143.Org_ID
            pF143.BUDGET_TYPE = mF143.BUDGET_TYPE
            If Not UpdateF143(pF143, pSUPPLIER_TYPE, pFINE_REMARK, lFINE_DAY) Then GoTo BEFORE_EXIT
         Else
            pF143.F128_ID = mF128_ID
            pF143.Org_ID = mORG_ID
            pF143.BUDGET_TYPE = mBUDGET_TYPE
            If Not InsertF143(pF143, pSUPPLIER_TYPE, pFINE_REMARK, lFINE_DAY) Then GoTo BEFORE_EXIT
         End If
         If Not GetF143(pF143.F143_ID, mF143) Then GoTo BEFORE_EXIT
         Call FillF143(mF143)
         Call SetModeF143(Initial)
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdDelete_Click(index As Integer)
On Error GoTo ErrHandle
If Not mLock.lockUI Then Exit Sub
   
   Select Case index
      Case 0
         If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
            GoTo BEFORE_EXIT
         End If
         If Not DeleteF140(mF140) Then GoTo BEFORE_EXIT
         Call ClearF140(mF140)
         Call FillF140(mF140)
         Call SetModeF140(Initial)
      
      Case 1
         If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
            GoTo BEFORE_EXIT
         End If
         If Not DeleteF143(mF143) Then GoTo BEFORE_EXIT
         Call ClearF143(mF143)
         Call FillF143(mF143)
         Call SetModeF143(Initial)
   End Select
   
   If mF140.F140_ID = "" And mF143.F143_ID = "" Then
      mSUPPLIER_TYPE = ""
      mFINE_REMARK = ""
      optSUPPLIER_TYPE(0).value = False
      optSUPPLIER_TYPE(1).value = False
      txtFINE_REMARK.Text = ""
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub cmdPrint_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim Errcode As Long
   Dim clsReport As clsReport
   
   Select Case index
      Case 0
         Set clsReport = New clsRptEMSF702
         Load frmPreview
         Set clsReport.VSPrinter = frmPreview.mSVSP
         Call clsReport.AddParam(mF140.F140_ID, "F140_ID")
      Case 1
         Set clsReport = New clsRptEMSF703
         Load frmPreview
         Set clsReport.VSPrinter = frmPreview.mSVSP
         Call clsReport.AddParam(mF143.F143_ID, "F143_ID")
   End Select
   
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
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

