VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS701 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7440
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7440
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdReqSpend 
      Caption         =   "ส่งหักงบฯ"
      Height          =   300
      Left            =   3630
      TabIndex        =   169
      Top             =   6720
      Width           =   1400
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   45
      TabIndex        =   7
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Left            =   3570
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   307
         Width           =   365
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
         TabIndex        =   9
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
      Begin EMS.SmartTextBox txtUPDATE_USER 
         Height          =   315
         Left            =   6390
         TabIndex        =   10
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
      Begin EMS.SmartTextBox txtCREATE_USER 
         Height          =   315
         Left            =   645
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   6300
         Width           =   2200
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
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   660
         Width           =   3352
         _ExtentX        =   5900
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
         TabIndex        =   1
         Top             =   1020
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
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
         Left            =   5430
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1020
         Width           =   1815
         _ExtentX        =   3201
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
         Left            =   5430
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1373
         Width           =   6095
         _ExtentX        =   10742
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
         TabIndex        =   15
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
         TabIndex        =   16
         Top             =   307
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14737632
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtNO 
         Height          =   315
         Left            =   7890
         TabIndex        =   17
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
         TabIndex        =   18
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
         Left            =   2415
         TabIndex        =   19
         Top             =   1380
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14737632
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF101_NO 
         Height          =   315
         Left            =   7890
         TabIndex        =   20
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
         TabIndex        =   21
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
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   180
         TabIndex        =   41
         Top             =   1830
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
      Begin VB.Frame Frame5 
         BackColor       =   &H00E8EFE0&
         Height          =   4005
         Left            =   135
         TabIndex        =   44
         Top             =   2205
         Width           =   11355
         Begin VB.Frame fraFine 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ค่าปรับ"
            Height          =   1605
            Left            =   6330
            TabIndex        =   76
            Top             =   2100
            Width           =   4845
            Begin VB.CheckBox chkFINE_FLAG 
               BackColor       =   &H00E8EFE0&
               Caption         =   "มีค่าปรับ"
               Height          =   315
               Left            =   330
               TabIndex        =   167
               Top             =   270
               Width           =   2115
            End
            Begin VB.CommandButton cmdFineDetail 
               Caption         =   "รายละเอียดค่าปรับ"
               Enabled         =   0   'False
               Height          =   375
               Left            =   2370
               TabIndex        =   81
               Top             =   600
               Width           =   2205
            End
            Begin MSMask.MaskEdBox mskF140_DATE 
               Height          =   300
               Left            =   1035
               TabIndex        =   77
               Top             =   660
               Width           =   1050
               _ExtentX        =   1852
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               MaxLength       =   10
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskF143_DATE 
               Height          =   300
               Left            =   1035
               TabIndex        =   79
               Top             =   1110
               Width           =   1050
               _ExtentX        =   1852
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               MaxLength       =   10
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtFINE_AMOUNT 
               Height          =   315
               Left            =   3270
               TabIndex        =   80
               TabStop         =   0   'False
               Top             =   1110
               Width           =   1290
               _ExtentX        =   2275
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label51 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "พ.1-43 วันที่"
               Height          =   255
               Left            =   150
               TabIndex        =   83
               Top             =   1170
               Width           =   960
            End
            Begin VB.Label Label52 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมค่าปรับ"
               Height          =   255
               Left            =   2310
               TabIndex        =   82
               Top             =   1170
               Width           =   855
            End
            Begin VB.Label Label50 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "พ.1-40 วันที่"
               Height          =   255
               Left            =   150
               TabIndex        =   78
               Top             =   720
               Width           =   960
            End
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            Caption         =   "สำหรับเจ้าหน้าที่ศูนย์เครื่องจักรกลผู้รับพัสดุ"
            Height          =   1380
            Left            =   195
            TabIndex        =   61
            Top             =   2325
            Width           =   5955
            Begin EMS.ComboSelect cboCONSIGNEE_NAME 
               Height          =   315
               Left            =   150
               TabIndex        =   168
               Top             =   540
               Width           =   2805
               _ExtentX        =   4948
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
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Left            =   2475
               Style           =   1  'Graphical
               TabIndex        =   75
               TabStop         =   0   'False
               Top             =   945
               Width           =   375
            End
            Begin EMS.SmartTextBox txtCONSIGNEE_POS 
               Height          =   315
               Left            =   3000
               TabIndex        =   62
               Top             =   555
               Width           =   2775
               _ExtentX        =   4895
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
            Begin MSMask.MaskEdBox mskCurrent_Date 
               Height          =   300
               Left            =   4305
               TabIndex        =   72
               Top             =   945
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskCONSIGNEE_DATE_P1 
               Height          =   300
               Left            =   1350
               TabIndex        =   74
               Top             =   945
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label49 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่บันทึก"
               Height          =   255
               Left            =   3330
               TabIndex        =   73
               Top             =   960
               Width           =   915
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ตรวจรับ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   375
               TabIndex        =   65
               Top             =   960
               Width           =   915
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1380
               TabIndex        =   64
               Top             =   255
               Width           =   315
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   3960
               TabIndex        =   63
               Top             =   255
               Width           =   735
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายชื่อคณะกรรมการตรวจรับพัสดุ"
            Height          =   1815
            Left            =   195
            TabIndex        =   45
            Top             =   315
            Width           =   5955
            Begin EMS.SmartTextBox txtCOMMITTEE1_NAME 
               Height          =   315
               Left            =   240
               TabIndex        =   46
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
               TabIndex        =   47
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
               TabIndex        =   48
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
               TabIndex        =   49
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
               TabIndex        =   50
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
               TabIndex        =   51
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
               TabIndex        =   52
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
               TabIndex        =   53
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
               TabIndex        =   54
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
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ความรับผิดชอบ"
               Height          =   255
               Left            =   4440
               TabIndex        =   60
               Top             =   270
               Width           =   1155
            End
            Begin VB.Label Label13 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "3"
               Height          =   255
               Left            =   60
               TabIndex        =   59
               Top             =   1320
               Width           =   315
            End
            Begin VB.Label Label12 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "2"
               Height          =   255
               Left            =   60
               TabIndex        =   58
               Top             =   945
               Width           =   315
            End
            Begin VB.Label Label11 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "1"
               Height          =   255
               Left            =   60
               TabIndex        =   57
               Top             =   570
               Width           =   315
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               Height          =   255
               Left            =   2820
               TabIndex        =   56
               Top             =   270
               Width           =   735
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อ"
               Height          =   255
               Left            =   1020
               TabIndex        =   55
               Top             =   270
               Width           =   315
            End
         End
         Begin EMS.SmartTextBox txtREMARK 
            Height          =   315
            Left            =   7125
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   1245
            Width           =   3960
            _ExtentX        =   6985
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
         Begin EMS.SmartTextBox txtMOF_DOC_NO 
            Height          =   315
            Left            =   7125
            TabIndex        =   67
            TabStop         =   0   'False
            Top             =   900
            Width           =   2100
            _ExtentX        =   3704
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
         Begin MSMask.MaskEdBox mskMOF_DOC_DATE 
            Height          =   300
            Left            =   10035
            TabIndex        =   71
            Top             =   900
            Width           =   1050
            _ExtentX        =   1852
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            MaxLength       =   10
            PromptChar      =   "_"
         End
         Begin VB.Label Label45 
            BackColor       =   &H00FDEDE8&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ฎีกา"
            Height          =   255
            Left            =   6435
            TabIndex        =   70
            Top             =   960
            Width           =   645
         End
         Begin VB.Label Label36 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FDEDE8&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   255
            Left            =   6375
            TabIndex        =   69
            Top             =   1260
            Width           =   705
         End
         Begin VB.Label Label46 
            BackColor       =   &H00FDEDE8&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ฎีกา"
            Height          =   255
            Left            =   9390
            TabIndex        =   68
            Top             =   960
            Width           =   630
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00E8EFE0&
         Height          =   4005
         Left            =   135
         TabIndex        =   42
         Top             =   2190
         Width           =   11355
         Begin VB.PictureBox pnlDetailNew 
            Appearance      =   0  'Flat
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   3645
            Left            =   90
            ScaleHeight     =   3645
            ScaleWidth      =   11175
            TabIndex        =   138
            Top             =   270
            Width           =   11175
            Begin EMS.SmartTextBox txtPLAN_CODE 
               Height          =   315
               Left            =   5310
               TabIndex        =   139
               TabStop         =   0   'False
               Top             =   720
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtPLAN_NAME 
               Height          =   675
               Left            =   1920
               TabIndex        =   140
               TabStop         =   0   'False
               Top             =   360
               Width           =   3330
               _ExtentX        =   5874
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtBUDGET_YEAR2 
               Height          =   315
               Left            =   3765
               TabIndex        =   141
               TabStop         =   0   'False
               Top             =   0
               Width           =   675
               _ExtentX        =   1191
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtFUND_CODE 
               Height          =   315
               Left            =   5310
               TabIndex        =   142
               TabStop         =   0   'False
               Top             =   1080
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtMONEY_CODE 
               Height          =   315
               Left            =   5310
               TabIndex        =   143
               TabStop         =   0   'False
               Top             =   1440
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtACT_CODE 
               Height          =   315
               Left            =   5310
               TabIndex        =   144
               TabStop         =   0   'False
               Top             =   2160
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtBUDGET_CODE 
               Height          =   315
               Left            =   5310
               TabIndex        =   145
               TabStop         =   0   'False
               Top             =   2520
               Width           =   1500
               _ExtentX        =   2646
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtFUND_RESERVE_NO 
               Height          =   315
               Left            =   5310
               TabIndex        =   146
               TabStop         =   0   'False
               Top             =   2880
               Width           =   1500
               _ExtentX        =   2646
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
            Begin EMS.SmartTextBox txtACT_NAME 
               Height          =   315
               Left            =   1920
               TabIndex        =   147
               TabStop         =   0   'False
               Top             =   2160
               Width           =   3330
               _ExtentX        =   5874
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
            Begin EMS.SmartTextBox txtBUDGET_NAME 
               Height          =   315
               Left            =   1920
               TabIndex        =   148
               TabStop         =   0   'False
               Top             =   2520
               Width           =   3330
               _ExtentX        =   5874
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
            Begin EMS.SmartTextBox txtAMOUNT 
               Height          =   315
               Left            =   7890
               TabIndex        =   149
               TabStop         =   0   'False
               Top             =   360
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtGF_NO 
               Height          =   315
               Left            =   7890
               TabIndex        =   150
               TabStop         =   0   'False
               Top             =   720
               Width           =   1395
               _ExtentX        =   2461
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtPO_NO 
               Height          =   315
               Left            =   7890
               TabIndex        =   151
               TabStop         =   0   'False
               Top             =   1080
               Width           =   3195
               _ExtentX        =   5636
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin MSMask.MaskEdBox mskGF_DATE 
               Height          =   315
               Left            =   10035
               TabIndex        =   152
               Top             =   720
               Width           =   1050
               _ExtentX        =   1852
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               MaxLength       =   10
               PromptChar      =   "_"
            End
            Begin VB.Label Label53 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "แผนงาน"
               Height          =   255
               Left            =   1170
               TabIndex        =   166
               Top             =   390
               Width           =   675
            End
            Begin VB.Label Label54 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัส"
               Height          =   255
               Left            =   5865
               TabIndex        =   165
               Top             =   60
               Width           =   375
            End
            Begin VB.Label Label55 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               Height          =   255
               Left            =   2805
               TabIndex        =   164
               Top             =   30
               Width           =   915
            End
            Begin VB.Label Label56 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสศูนย์ต้นทุน"
               Height          =   255
               Left            =   720
               TabIndex        =   163
               Top             =   1110
               Width           =   1155
            End
            Begin VB.Label Label57 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสแหล่งของเงิน"
               Height          =   255
               Left            =   600
               TabIndex        =   162
               Top             =   1440
               Width           =   1275
            End
            Begin VB.Label Label58 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รายการผูกพันงบประมาณ"
               Height          =   255
               Left            =   60
               TabIndex        =   161
               Top             =   1770
               Width           =   1815
            End
            Begin VB.Label Label59 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสกิจกรรมหลัก"
               Height          =   255
               Left            =   630
               TabIndex        =   160
               Top             =   2190
               Width           =   1245
            End
            Begin VB.Label Label60 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสงบประมาณ"
               Height          =   255
               Left            =   750
               TabIndex        =   159
               Top             =   2580
               Width           =   1125
            End
            Begin VB.Label Label61 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่เอกสารสำรองเงิน"
               Height          =   255
               Left            =   240
               TabIndex        =   158
               Top             =   2940
               Width           =   1635
            End
            Begin VB.Label Label62 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงิน"
               Height          =   255
               Left            =   7020
               TabIndex        =   157
               Top             =   420
               Width           =   825
            End
            Begin VB.Label Label63 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               Height          =   255
               Left            =   9330
               TabIndex        =   156
               Top             =   390
               Width           =   435
            End
            Begin VB.Label Label64 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ GF"
               Height          =   255
               Left            =   7170
               TabIndex        =   155
               Top             =   750
               Width           =   675
            End
            Begin VB.Label Label65 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ PO"
               Height          =   255
               Left            =   7170
               TabIndex        =   154
               Top             =   1080
               Width           =   675
            End
            Begin VB.Label Label66 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   255
               Left            =   9450
               TabIndex        =   153
               Top             =   750
               Width           =   540
            End
         End
         Begin VB.PictureBox pnlDetailOld 
            Appearance      =   0  'Flat
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   3645
            Left            =   90
            ScaleHeight     =   3645
            ScaleWidth      =   11175
            TabIndex        =   84
            Top             =   270
            Width           =   11175
            Begin EMS.SmartTextBox txtCODE1 
               Height          =   315
               Left            =   4200
               TabIndex        =   85
               TabStop         =   0   'False
               Top             =   360
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   4200
               TabIndex        =   86
               TabStop         =   0   'False
               Top             =   720
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   4200
               TabIndex        =   87
               TabStop         =   0   'False
               Top             =   1440
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   4200
               TabIndex        =   88
               TabStop         =   0   'False
               Top             =   1800
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   9240
               TabIndex        =   89
               TabStop         =   0   'False
               Top             =   360
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   9240
               TabIndex        =   90
               TabStop         =   0   'False
               Top             =   720
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   810
               TabIndex        =   91
               TabStop         =   0   'False
               Top             =   360
               Width           =   3330
               _ExtentX        =   5874
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtDESC2 
               Height          =   315
               Left            =   1035
               TabIndex        =   92
               TabStop         =   0   'False
               Top             =   720
               Width           =   3105
               _ExtentX        =   5477
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtDESC3 
               Height          =   315
               Left            =   810
               TabIndex        =   93
               TabStop         =   0   'False
               Top             =   1440
               Width           =   3330
               _ExtentX        =   5874
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtDESC4 
               Height          =   315
               Left            =   1305
               TabIndex        =   94
               TabStop         =   0   'False
               Top             =   1800
               Width           =   2835
               _ExtentX        =   5001
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   7110
               TabIndex        =   95
               TabStop         =   0   'False
               Top             =   360
               Width           =   2070
               _ExtentX        =   3651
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
            Begin EMS.SmartTextBox txtDESC6 
               Height          =   315
               Left            =   6660
               TabIndex        =   96
               TabStop         =   0   'False
               Top             =   720
               Width           =   2520
               _ExtentX        =   4445
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   6675
               TabIndex        =   97
               TabStop         =   0   'False
               Top             =   1440
               Width           =   2505
               _ExtentX        =   4419
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtAPPR_SEQ 
               Height          =   315
               Left            =   6675
               TabIndex        =   98
               TabStop         =   0   'False
               Top             =   3240
               Width           =   1515
               _ExtentX        =   2672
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
            Begin EMS.SmartTextBox txtDESC8 
               Height          =   315
               Left            =   9240
               TabIndex        =   99
               TabStop         =   0   'False
               Top             =   2880
               Width           =   1885
               _ExtentX        =   3334
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtBUDGET_YEAR 
               Height          =   315
               Left            =   2655
               TabIndex        =   100
               TabStop         =   0   'False
               Top             =   0
               Width           =   675
               _ExtentX        =   1191
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   9240
               TabIndex        =   101
               TabStop         =   0   'False
               Top             =   1440
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtDESC9 
               Height          =   315
               Left            =   810
               TabIndex        =   102
               TabStop         =   0   'False
               Top             =   1080
               Width           =   3330
               _ExtentX        =   5874
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtCODE9 
               Height          =   315
               Left            =   4200
               TabIndex        =   103
               TabStop         =   0   'False
               Top             =   1080
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   6675
               TabIndex        =   104
               TabStop         =   0   'False
               Top             =   2880
               Width           =   1515
               _ExtentX        =   2672
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   10005
               TabIndex        =   105
               TabStop         =   0   'False
               Top             =   360
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   10005
               TabIndex        =   106
               TabStop         =   0   'False
               Top             =   720
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   10005
               TabIndex        =   107
               TabStop         =   0   'False
               Top             =   1440
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   9240
               TabIndex        =   108
               TabStop         =   0   'False
               Top             =   1080
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   6660
               TabIndex        =   109
               TabStop         =   0   'False
               Top             =   1080
               Width           =   2520
               _ExtentX        =   4445
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   10005
               TabIndex        =   110
               TabStop         =   0   'False
               Top             =   1080
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   6675
               TabIndex        =   111
               TabStop         =   0   'False
               Top             =   1800
               Width           =   2505
               _ExtentX        =   4419
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtCODE72 
               Height          =   315
               Left            =   9240
               TabIndex        =   112
               TabStop         =   0   'False
               Top             =   1800
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   10005
               TabIndex        =   113
               TabStop         =   0   'False
               Top             =   1800
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   6675
               TabIndex        =   114
               TabStop         =   0   'False
               Top             =   2160
               Width           =   2505
               _ExtentX        =   4419
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtCODE73 
               Height          =   315
               Left            =   9240
               TabIndex        =   115
               TabStop         =   0   'False
               Top             =   2160
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   10005
               TabIndex        =   116
               TabStop         =   0   'False
               Top             =   2160
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   6675
               TabIndex        =   117
               TabStop         =   0   'False
               Top             =   2520
               Width           =   2505
               _ExtentX        =   4419
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtCODE74 
               Height          =   315
               Left            =   9240
               TabIndex        =   118
               TabStop         =   0   'False
               Top             =   2520
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
               Left            =   10005
               TabIndex        =   119
               TabStop         =   0   'False
               Top             =   2520
               Width           =   1125
               _ExtentX        =   1984
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox mskAPPR_DATE_P2 
               Height          =   315
               Left            =   9240
               TabIndex        =   120
               TabStop         =   0   'False
               Top             =   3240
               Width           =   1110
               _ExtentX        =   1958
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
            Begin VB.Label Label18 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "แผนงาน"
               Height          =   255
               Left            =   0
               TabIndex        =   137
               Top             =   360
               Width           =   675
            End
            Begin VB.Label Label20 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "งาน/โครงการ"
               Height          =   255
               Left            =   0
               TabIndex        =   136
               Top             =   720
               Width           =   1005
            End
            Begin VB.Label Label21 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "กิจกรรม"
               Height          =   255
               Left            =   0
               TabIndex        =   135
               Top             =   1440
               Width           =   915
            End
            Begin VB.Label Label22 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกล เจ้าของงบประมาณ"
               Height          =   435
               Left            =   0
               TabIndex        =   134
               Top             =   1800
               Width           =   1290
            End
            Begin VB.Label Label23 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "หมวดรายจ่ายตามงบประมาณ"
               Height          =   255
               Left            =   5040
               TabIndex        =   133
               Top             =   360
               Width           =   2055
            End
            Begin VB.Label Label24 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "หมวดรายจ่ายที่ขอเบิก"
               Height          =   255
               Left            =   5040
               TabIndex        =   132
               Top             =   720
               Width           =   1575
            End
            Begin VB.Label Label29 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสย่อยหมวดรายจ่าย"
               Height          =   255
               Left            =   5040
               TabIndex        =   131
               Top             =   1440
               Width           =   1590
            End
            Begin VB.Label Label30 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัส"
               Height          =   255
               Left            =   4395
               TabIndex        =   130
               Top             =   60
               Width           =   375
            End
            Begin VB.Label Label31 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รวมเงิน"
               Height          =   255
               Left            =   8640
               TabIndex        =   129
               Top             =   2895
               Width           =   555
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "อนุมัติงวดที่"
               Height          =   255
               Left            =   5730
               TabIndex        =   128
               Top             =   3240
               Width           =   855
            End
            Begin VB.Label Label33 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงวันที่"
               Height          =   255
               Left            =   8670
               TabIndex        =   127
               Top             =   3240
               Width           =   495
            End
            Begin VB.Label Label34 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               Height          =   255
               Left            =   1695
               TabIndex        =   126
               Top             =   30
               Width           =   915
            End
            Begin VB.Label Label42 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "งบรายจ่าย"
               Height          =   255
               Left            =   0
               TabIndex        =   125
               Top             =   1080
               Width           =   825
            End
            Begin VB.Label Label43 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "ฉบับ"
               Height          =   255
               Left            =   8250
               TabIndex        =   124
               Top             =   2895
               Width           =   360
            End
            Begin VB.Label Label44 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนใบสำคัญ"
               Height          =   255
               Left            =   5415
               TabIndex        =   123
               Top             =   2895
               Width           =   1185
            End
            Begin VB.Label Label47 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัส"
               Height          =   255
               Left            =   9450
               TabIndex        =   122
               Top             =   105
               Width           =   375
            End
            Begin VB.Label Label48 
               BackColor       =   &H00FDEDE8&
               BackStyle       =   0  'Transparent
               Caption         =   "จำนวนเงิน"
               Height          =   255
               Left            =   10185
               TabIndex        =   121
               Top             =   105
               Width           =   825
            End
         End
         Begin VB.Label Label41 
            BackColor       =   &H00FFF0E1&
            Caption         =   "บาท"
            Height          =   255
            Left            =   11355
            TabIndex        =   43
            Top             =   3210
            Visible         =   0   'False
            Width           =   270
         End
      End
      Begin EMS.SmartTextBox mskDATE_P6 
         Height          =   315
         Left            =   10485
         TabIndex        =   171
         TabStop         =   0   'False
         Top             =   1020
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox mskF128_DATE_P4 
         Height          =   315
         Left            =   10485
         TabIndex        =   172
         TabStop         =   0   'False
         Top             =   660
         Width           =   1035
         _ExtentX        =   1826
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
      Begin EMS.SmartTextBox mskF101_DATE_P5 
         Height          =   315
         Left            =   10485
         TabIndex        =   173
         TabStop         =   0   'False
         Top             =   300
         Width           =   1035
         _ExtentX        =   1826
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบตรวจรับเลขที่"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   180
         TabIndex        =   39
         Top             =   360
         Width           =   1125
      End
      Begin VB.Label Label28 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   165
         TabIndex        =   38
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label27 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2940
         TabIndex        =   37
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label26 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8730
         TabIndex        =   36
         Top             =   6300
         Width           =   1095
      End
      Begin VB.Label Label25 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   35
         Top             =   6300
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4275
         TabIndex        =   34
         Top             =   360
         Width           =   480
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดซื้อ / จัดจ้าง"
         Height          =   195
         Left            =   315
         TabIndex        =   33
         Top             =   720
         Width           =   990
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทสิ่งของ"
         Height          =   255
         Left            =   330
         TabIndex        =   32
         Top             =   1050
         Width           =   975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทใบเบิก"
         Height          =   195
         Left            =   4350
         TabIndex        =   31
         Top             =   1080
         Width           =   1035
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10110
         TabIndex        =   30
         Top             =   1080
         Width           =   315
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันสิ้นสุดการส่งมอบ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1020
         TabIndex        =   29
         Top             =   1433
         Width           =   1350
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ตรวจรับแล้วส่งพัสดุไปที่"
         Height          =   195
         Left            =   3735
         TabIndex        =   28
         Top             =   1433
         Width           =   1650
      End
      Begin VB.Label Label35 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบสั่งซื้อ/สั่งจ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6450
         TabIndex        =   27
         Top             =   720
         Width           =   1395
      End
      Begin VB.Label Label37 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่"
         Height          =   195
         Left            =   7485
         TabIndex        =   26
         Top             =   1080
         Width           =   360
      End
      Begin VB.Label Label38 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "โดยวิธี"
         Height          =   195
         Left            =   1980
         TabIndex        =   25
         Top             =   720
         Width           =   465
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10110
         TabIndex        =   24
         Top             =   720
         Width           =   315
      End
      Begin VB.Label Label39 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         Height          =   195
         Left            =   10110
         TabIndex        =   23
         Top             =   360
         Width           =   315
      End
      Begin VB.Label Label40 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบขอซื้อ/จ้างเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6600
         TabIndex        =   22
         Top             =   360
         Width           =   1245
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10470
      TabIndex        =   6
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "ตรวจรับ"
      Enabled         =   0   'False
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExcept 
      Caption         =   "ยกเลิก"
      Enabled         =   0   'False
      Height          =   300
      Left            =   1290
      TabIndex        =   3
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
      Left            =   2460
      TabIndex        =   4
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10470
      TabIndex        =   40
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancelReqSpend 
      Caption         =   "ยกเลิกส่งหักงบฯ"
      Height          =   300
      Left            =   3630
      TabIndex        =   170
      Top             =   6720
      Width           =   1400
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11895
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS701"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS701"
Private Const FORM_TITLE = "การตรวจรับอะไหล่ จากการจัดซื้อ / จัดจ้าง"
Private Const SCREEN_ID = "EMSS701"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode
Private ScreenMode As String

Private lost_focus_f1281_no As String
Private num_current_tab As Long

Private mOld_Doc_no As String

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
   
   F128_NO As String
   F128_DATE As String
   CONSIGN_LOC As String
   F020_ID As String
   F020_NO As String
   F020_DATE As String
   PART_TYPE As String
   PART_REQ_ID As String
   
   doc_date As String
   
   SERVICE_PRIVATE_ID As String
   DOC_NO As String
   START_DATE As String
   F1281_NO As String
   F1281_DATE_P3 As String
   EXPIRE_DATE_P2 As String
   CONSIGNEE_NAME As String
   CONSIGNEE_POS As String
   CONSIGNEE_DATE As String
   CONSIGN_DATE As String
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
   SUPPLIER_NAME As String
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
   
   JOURNAL_DATETIME As String
   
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
   
   F140_ID As String
   F140_NO As String
   F140_DATE As String
   F143_ID As String
   F143_NO As String
   F143_DATE As String
End Type
Private mF1281_701 As TypeInput_Stack
Private OldmF1281_701 As TypeInput_Stack

Private OldtxtF128_ID As String
Private OldtxtORG_ID As String
Private OldtxtORG_CODE As String
Private OldtxtORG_NAME As String
Private OldtxtBUDGET_TYPE As String
Private OldtxtF101_ID As String
Private OldtxtREQ_TYPE As String
Private OldtxtPROCURE_TYPE As String
Private OldtxtPROCURE_METHOD As String
Private OldtxtF020_ID As String
Private OldtxtPART_TYPE As String
Private OldtxtPART_REQ_ID

Private OldtxtSERVICE_PRIVATE_ID As String

Private OldcboCONSIGNEE_NAME As String
Private OldtxtCONSIGNEE_POS As String
Private OldmskCONSIGNEE_DATE_P1 As String
Private OldtxtREMARK As String

Private OldtxtMOF_DOC_NO As String
Private OldmskMOF_DOC_DATE As String

Private mAccImplementFlag As Boolean
Private mServiceOption As String

Private Const CONST_DEBIT_STATUS_Y = "Y"  'ส่งหักงบฯ แล้ว
Private Const CONST_DEBIT_STATUS_N = "N" 'ยังไม่ส่งหักงบฯ
Private Const CONST_DEBIT_STATUS_C = "C"  'หักงบฯ แล้ว

Private Const ACC_SERVICE_OPTION_APPROVE = "A"
Private Const ACC_SERVICE_OPTION_CANCEL = "C"
'Private mNewProcuteMethod As String

Private WithEvents mFrmEMSS748 As frmEMSS748
Attribute mFrmEMSS748.VB_VarHelpID = -1


Private Sub cboCONSIGNEE_NAME_Change()
   txtCONSIGNEE_POS.Text = cboCONSIGNEE_NAME.Text2
End Sub

Private Sub cboCONSIGNEE_NAME_Click()
   txtCONSIGNEE_POS.Text = cboCONSIGNEE_NAME.Text2
End Sub

'DELETE 6/1/2011
'Private Sub chkFineFlag_Click()
'   On Error Resume Next
'   If chkFineFlag.value = vbChecked Then
'      txtFINE_AMOUNT.Enabled = True
'      txtFINE_REMARK.Enabled = True
'   Else
'      txtFINE_AMOUNT.Text = ""
'      txtFINE_REMARK.Text = ""
'      txtFINE_AMOUNT.Enabled = False
'      txtFINE_REMARK.Enabled = False
'   End If
'End Sub

Private Sub cmdAccept_Click()
On Error GoTo ErrHandle
Dim present_tab As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call SAVEOLD
   ScreenMode = "Accept"
   iModeOld = iMode
   iMode = Edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   present_tab = num_current_tab
      
   If present_tab = 1 Then
      SmartTab1.Selected(0) = True
      num_current_tab = 0
   End If
   
   If mF1281_701.CONSIGNEE_DATE <> "" And mF1281_701.CONSIGNEE_DATE <> "" Then
      'mskCONSIGNEE_DATE_P1.Text = ThaiDate(ChangeFormatDate(mF1281_701.CONSIGNEE_DATE))
      mskCurrent_Date.Text = ThaiDate(ChangeFormatDate(mF1281_701.CONSIGNEE_DATE))
   Else
      'mskCONSIGNEE_DATE_P1.Text = ThaiDate(ChangeFormatDate(mF1281_701.CONSIGN_DATE))
      mskCurrent_Date.Text = ThaiDate(ChangeFormatDate(mF1281_701.CONSIGN_DATE))
   End If
   
   If cboCONSIGNEE_NAME.Enabled Then
      mLock.UnlockUI
      cboCONSIGNEE_NAME.SetFocus
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskCONSIGNEE_DATE_P1)
   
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

Private Sub cmdExcept_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
      
      ScreenMode = "Except"
      iModeOld = iMode
      iMode = Edit
      Call SAVEOLD
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExcept_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Me.Hide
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

Public Function Login() As Boolean
On Error GoTo ErrHandle
    
   Login = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Login")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   If MySaveClick Then
      Me.Enabled = True
      
      Select Case ScreenMode
         Case "Accept"
               cmdAccept.Enabled = False
               cmdExcept.Enabled = True
               cmdExcept.Visible = True
               ScreenMode = "Except"
         Case "Except"
               Call GETOLD
               cboCONSIGNEE_NAME.Locked = False
               cboCONSIGNEE_NAME.Text = ""
               cboCONSIGNEE_NAME.Locked = True
               txtCONSIGNEE_POS.Locked = False
               txtCONSIGNEE_POS.Text = ""
               txtCONSIGNEE_POS.Locked = True
               mskCONSIGNEE_DATE_P1.Text = gConstMskDate
               mskCurrent_Date.Text = ""
               cmdExcept.Enabled = False
               cmdAccept.Enabled = True
               cmdAccept.Visible = True
               
               ScreenMode = "Accept"
               
               'DELETE 6/1/2011
               'chkFineFlag.value = vbUnchecked
               'fraFine.Visible = False
      End Select
      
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   
   If Not mLock.lockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      frmEMSS720.show vbModal, Me
      If frmEMSS720.Choose Then
         
         Call ClearField
         Call Clear_mF1281_701
         mF1281_701.F128_ID = frmEMSS720.gF128_ID
         mF1281_701.F1281_NO = frmEMSS720.gF1281_NO
         mF1281_701.F128_DATE = frmEMSS720.gF1281_DATE
         If Not LoadData Then
            If txtF1281_NO.Enabled And txtF1281_NO.Visible Then
               mLock.UnlockUI
               txtF1281_NO.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If Trim$(cboCONSIGNEE_NAME.Text) = "" And Trim$(txtCONSIGNEE_POS.Text) = "" Then
            ScreenMode = "Accept"
         Else
            ScreenMode = "Except"
         End If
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
   Call Unload(frmEMSS720)
   Set frmEMSS720 = Nothing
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

Private Sub cmdReqSpend_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   mServiceOption = ACC_SERVICE_OPTION_APPROVE
   
   If MsgBox(GetMsg(Confirmation, "ส่งหักงบฯ "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not UpdateF101AccStatus Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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
   
   mServiceOption = ACC_SERVICE_OPTION_CANCEL
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกส่งหักงบฯ "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   If Not UpdateF101AccStatus Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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

Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

      iModeOld = iMode
            
      frmEMSS720.show vbModal, Me
      If frmEMSS720.Choose Then
         
         Call ClearField
         Call Clear_mF1281_701
         mF1281_701.F128_ID = frmEMSS720.gF128_ID
         mF1281_701.F1281_NO = frmEMSS720.gF1281_NO
         mF1281_701.F128_DATE = frmEMSS720.gF1281_DATE
         Call LoadData
         If Trim$(cboCONSIGNEE_NAME.Text) = "" And Trim$(txtCONSIGNEE_POS.Text) = "" Then
            ScreenMode = "Accept"
         Else
            ScreenMode = "Except"
         End If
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
   Call Unload(frmEMSS720)
   Set frmEMSS720 = Nothing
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
   Call mLock.Init(Me)

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAccept.tag = "CONFIRM"
   cmdExcept.tag = "CANCEL"
   cmdSearch.tag = "SEARCH"
   cmdView.tag = "SEARCH"
   cmdFineDetail.tag = "FINE"
   cmdReqSpend.tag = "REQ_SPEND"
   cmdCancelReqSpend.tag = "CANCEL_REQ_SPEND"
   
   iMode = Initial
   Call InitForm_Style(Me, True, True, True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   'Tab
   Frame5.BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   fraFine.BackColor = COLOR_TAB_PANEL
   chkFINE_FLAG.BackColor = COLOR_TAB_PANEL
   Frame4.BackColor = COLOR_TAB_PANEL
   pnlDetailOld.BackColor = COLOR_TAB_PANEL
   pnlDetailNew.BackColor = COLOR_TAB_PANEL
   
   SmartTab1.AddMenu ("สำหรับเจ้าหน้าที่ศูนย์เครื่องจักรกลผู้รับพัสดุ")
   SmartTab1.AddMenu ("สำหรับเจ้าหน้าที่ศูนย์เครื่องจักรกลผู้ทำสัญญา/ใบสั่ง")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   num_current_tab = 0
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   cboCONSIGNEE_NAME.Clone = gCboOfficer
   cboCONSIGNEE_NAME.LockLevel = cbsOffice
   
   pnlDetailOld.Visible = False
   pnlDetailNew.Visible = True
   
   lost_focus_f1281_no = ""
   mOld_Doc_no = ""
   'mNewProcuteMethod = ""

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



Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
'   Call GetOld
'   Call GetOld_mF1281_701

   '/******* 15/10/04 ********/
   If ScreenMode <> "Except" Then
      Call GETOLD
      cboCONSIGNEE_NAME.Text = ""
      txtCONSIGNEE_POS.Text = ""
      mskCONSIGNEE_DATE_P1.Text = gConstMskDate
      mskCurrent_Date.Text = ""
   End If
   '/******* 15/10/04 ********/
   
   iMode = iModeOld
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
    Select Case p_iActMode
        Case Initial

            cmdAccept.Enabled = False
            cmdExcept.Enabled = False
            cmdSave.Enabled = True
            cmdCancel.Enabled = True
            
            cmdAccept.Visible = True
            cmdExcept.Visible = True
            cmdSave.Visible = False
            cmdCancel.Visible = False
            
            cmdSearch.Visible = True
            cmdReqSpend.Visible = False
            cmdCancelReqSpend.Visible = False
            
            cmdExit.Visible = True
            
            txtF1281_NO.Enabled = True
            txtF1281_NO.Locked = False
            cboCONSIGNEE_NAME.Enabled = True
            cboCONSIGNEE_NAME.Locked = True
            txtCONSIGNEE_POS.Enabled = True
            txtCONSIGNEE_POS.Locked = True
'            txtREMARK.Enabled = True
'            txtREMARK.Locked = True

            mskCONSIGNEE_DATE_P1.Enabled = False
            cmdDate.Enabled = False
            
            'DELETE 6/1/2011
            'chkFineFlag.value = vbUnchecked
            'fraFine.Visible = False
            chkFINE_FLAG.Enabled = False
            cmdFineDetail.Enabled = False

            ScreenMode = ""

        Case Add

        Case Edit
            
            If ScreenMode = "Accept" Then
               cmdAccept.Enabled = False
               cmdExcept.Enabled = False
               cmdExcept.Visible = False
               txtF1281_NO.Enabled = True
               txtF1281_NO.Locked = False
               cboCONSIGNEE_NAME.Enabled = True
               cboCONSIGNEE_NAME.Locked = False
               txtCONSIGNEE_POS.Enabled = True
               txtCONSIGNEE_POS.Locked = False
'               txtREMARK.Enabled = True
'               txtREMARK.Locked = False
               mskCONSIGNEE_DATE_P1.Enabled = True
               cmdDate.Enabled = True
               
'DELETE 6/1/2011
'               chkFineFlag.Enabled = True
'               txtFINE_AMOUNT.Locked = False
'               txtFINE_REMARK.Locked = False
                              
            ElseIf ScreenMode = "Except" Then
               cmdExcept.Enabled = False
               cmdAccept.Enabled = False
               cmdAccept.Visible = False
               txtF1281_NO.Enabled = True
               txtF1281_NO.Locked = False
               cboCONSIGNEE_NAME.Enabled = True
               cboCONSIGNEE_NAME.Locked = True
               txtCONSIGNEE_POS.Enabled = True
               txtCONSIGNEE_POS.Locked = True
'               txtREMARK.Enabled = True
'               txtREMARK.Locked = True
               mskCONSIGNEE_DATE_P1.Enabled = False
               cmdDate.Enabled = False
            End If
            
            chkFINE_FLAG.Enabled = False
            cmdFineDetail.Enabled = False
            
            cmdReqSpend.Visible = False
            cmdCancelReqSpend.Visible = False

        Case Ready
            
        
'            cmdAccept.Enabled = cBoolTag(cmdAccept.Tag)
'            cmdExcept.Enabled = cBoolTag(cmdExcept.Tag)
'
'            cmdAccept.Visible = True
'            cmdExcept.Visible = True
'
'            txtF1281_NO.Enabled = True
'            txtF1281_NO.Locked = False
'            cboCONSIGNEE_NAME.Enabled = True
'            cboCONSIGNEE_NAME.Locked = True
'            txtCONSIGNEE_POS.Enabled = True
'            txtCONSIGNEE_POS.Locked = True
'            txtREMARK.Enabled = True
'            txtREMARK.Locked = True
            
            If ScreenMode = "Accept" Then
               cmdAccept.Enabled = cBoolTag(cmdAccept.tag)
               cmdAccept.Visible = True
               cmdExcept.Enabled = False
               cmdExcept.Visible = False
               
               cmdReqSpend.Visible = False
               cmdCancelReqSpend.Visible = False
               
            ElseIf ScreenMode = "Except" Then
               cmdExcept.Visible = True
               cmdExcept.Enabled = cBoolTag(cmdExcept.tag)
               cmdAccept.Enabled = False
               cmdAccept.Visible = False
               
               Select Case mF1281_701.DEBIT_STATUS
                  Case CONST_DEBIT_STATUS_N
                     If (mAccImplementFlag And gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code) Then
                        cmdReqSpend.Visible = True
                        cmdCancelReqSpend.Visible = False
                        cmdReqSpend.Enabled = cBoolTag(cmdReqSpend.tag)
                        cmdCancelReqSpend.Enabled = False
                     Else
                        cmdReqSpend.Visible = False
                        cmdCancelReqSpend.Visible = False
                        cmdReqSpend.Enabled = False
                        cmdCancelReqSpend.Enabled = False
                     End If
                     
                  Case CONST_DEBIT_STATUS_Y
                     If mAccImplementFlag Then
                        cmdReqSpend.Visible = False
                        cmdCancelReqSpend.Visible = True
                        cmdReqSpend.Enabled = False
                        cmdCancelReqSpend.Enabled = cBoolTag(cmdCancelReqSpend.tag)
                     Else
                        cmdReqSpend.Visible = False
                        cmdCancelReqSpend.Visible = False
                        cmdReqSpend.Enabled = False
                        cmdCancelReqSpend.Enabled = False
                     End If
                  Case CONST_DEBIT_STATUS_C
                     If mAccImplementFlag Then
                        cmdReqSpend.Visible = False
                        cmdCancelReqSpend.Visible = True
                        cmdReqSpend.Enabled = False
                        cmdCancelReqSpend.Enabled = False
                     Else
                        cmdReqSpend.Visible = False
                        cmdCancelReqSpend.Visible = False
                        cmdReqSpend.Enabled = False
                        cmdCancelReqSpend.Enabled = False
                     End If
               End Select
            End If
            
            cboCONSIGNEE_NAME.Enabled = True
            cboCONSIGNEE_NAME.Locked = True
            txtCONSIGNEE_POS.Enabled = True
            txtCONSIGNEE_POS.Locked = True
'            txtREMARK.Enabled = True
'            txtREMARK.Locked = True
            
            mskCONSIGNEE_DATE_P1.Enabled = False
            cmdDate.Enabled = False
            
'DELETE 6/1/2011
'            chkFineFlag.Enabled = False
'            txtFINE_AMOUNT.Locked = True
'            txtFINE_REMARK.Locked = True
            If mF1281_701.FINE_FLAG = "Y" Then
               chkFINE_FLAG.Enabled = False
            Else
               chkFINE_FLAG.Enabled = True And mskMOF_DOC_DATE.Text = ""
            End If
            If chkFINE_FLAG.value = vbChecked Then
               cmdFineDetail.Enabled = cBoolTag(cmdFineDetail.tag)
            Else
               cmdFineDetail.Enabled = False
            End If
                   
        Case Else
            'MsgBox "NO CASE"
   End Select

BEFORE_EXIT:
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
      End If
   Next
   
   chkFINE_FLAG.value = vbUnchecked
   pnlDetailOld.Visible = True
   pnlDetailNew.Visible = False
   lost_focus_f1281_no = ""

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_Except(TEMP_TEXT As String)
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.name <> TEMP_TEXT Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = gConstMskDate
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
      End If
   Next
   
   chkFINE_FLAG.value = vbUnchecked
   pnlDetailOld.Visible = True
   pnlDetailNew.Visible = False
   lost_focus_f1281_no = ""

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_Except")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sService_option As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim sBUDGET_TYPE As String
Dim sORG_ID As String
Dim sF1281_NO As String
Dim sDocCount As Long

   LoadData = False
   
   If mF1281_701.F1281_NO = "" Then
      sF1281_NO = Trim$(txtF1281_NO.Text)
   Else
      sF1281_NO = mF1281_701.F1281_NO
   End If
      
   pSASD = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   sBUDGET_TYPE = gCurrBudgetEquipType
   sORG_ID = gUser.Org_ID
   
   If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
   
   If sF1281_NO <> "" Then
      If Not modUtil.SASDAddVar(gSASc, pSASD, "F1281_NO", sF1281_NO) Then GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
   
   'CALL SERVICE E6_GetF128_1
'   rcode = gSASc.CallService("E7_GetF128_1", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E7_GetF128_1" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not modUtil.CallService(gSASc, "E7_GetF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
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
            'Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            Call GetResMsg(0, GetMsg(Load_Data_Fail, pMsgDetail), pMsg, vbInformation, MSG_TITLE_INFORMATION)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_OVER_MAX_LIMIT_ROW ' 1007
      End Select
   End If
   
   'sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   'Rowcount = val(sData)

   'OUTPUT
      mF1281_701.F128_ID = gSASc.SASDGetValue(rcode, "F128_ID")
      mF1281_701.Org_ID = gSASc.SASDGetValue(rcode, "ORG_ID")
      mF1281_701.Org_Code = gSASc.SASDGetValue(rcode, "ORG_CODE")
      mF1281_701.Org_Name = gSASc.SASDGetValue(rcode, "ORG_NAME")
      mF1281_701.BUDGET_TYPE = gSASc.SASDGetValue(rcode, "BUDGET_TYPE")
      mF1281_701.F101_ID = gSASc.SASDGetValue(rcode, "F101_ID")
      
      mF1281_701.F101_NO = gSASc.SASDGetValue(rcode, "F101_NO")
      txtF101_NO.Text = mF1281_701.F101_NO
      
      mF1281_701.F101_DATE = gSASc.SASDGetValue(rcode, "F101_DATE")
      
      If ChangeFormatDate(mF1281_701.F101_DATE) <> "" Then
         mskF101_DATE_P5.Text = ThaiDate(ChangeFormatDate(mF1281_701.F101_DATE))
      Else
         mskF101_DATE_P5.Text = ChangeFormatDate(mF1281_701.F101_DATE)
      End If
            
      mF1281_701.Req_Type = gSASc.SASDGetValue(rcode, "REQ_TYPE")
      txtREQ_TYPE.Text = Get_Return_Value_Name("REQ_TYPE", mF1281_701.Req_Type)
      
      mF1281_701.PROCURE_TYPE = gSASc.SASDGetValue(rcode, "PROCURE_TYPE")
      mF1281_701.PROCURE_METHOD = gSASc.SASDGetValue(rcode, "PROCURE_METHOD")
      mF1281_701.PROCURE_METHOD_DESC = gSASc.SASDGetValue(rcode, "PROCURE_METHOD_DESC")
'      mNewProcuteMethod = gSASc.SASDGetValue(rcode, "NEW_PROCURE_METHOD")
'      If mNewProcuteMethod <> "" Then
'            Select Case mNewProcuteMethod
'                Case "1":   txtPROCURE_METHOD.Text = "คัดเลือก"
'                Case "2":   txtPROCURE_METHOD.Text = "เฉพาะเจาะจง"
'                Case "3":   txtPROCURE_METHOD.Text = "ประกาศเชิญชวนทั่วไป (ตลาดอิเล็กทรอนิกส์)"
'                Case "4":   txtPROCURE_METHOD.Text = "ประกาศเชิญชวนทั่วไป (ประกวดราคาอิเล็กทรอนิกส์)"
'                Case "5":   txtPROCURE_METHOD.Text = "ประกาศเชิญชวนทั่วไป (สอบราคา)"
'            End Select
'      Else
'          txtPROCURE_METHOD.Text = Get_Return_Value_Name("PROCURE_METHOD", mF1281_701.PROCURE_METHOD)
'      End If
      txtPROCURE_METHOD.Text = mF1281_701.PROCURE_METHOD_DESC
      
      mF1281_701.PART_TYPE = gSASc.SASDGetValue(rcode, "PART_TYPE")
      txtPART_TYPE.Text = mF1281_701.PART_TYPE
      
      mF1281_701.COMMITTEE1_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE1_NAME")
      txtCOMMITTEE1_NAME.Text = mF1281_701.COMMITTEE1_NAME
      
      mF1281_701.COMMITTEE1_POS = gSASc.SASDGetValue(rcode, "COMMITTEE1_POS")
      txtCOMMITTEE1_POS.Text = mF1281_701.COMMITTEE1_POS
      
      mF1281_701.COMMITTEE1_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE1_RES"))
      txtCOMMITTEE1_RES.Text = mF1281_701.COMMITTEE1_RES
      
      mF1281_701.COMMITTEE2_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE2_NAME")
      txtCOMMITTEE2_NAME.Text = mF1281_701.COMMITTEE2_NAME
      
      mF1281_701.COMMITTEE2_POS = gSASc.SASDGetValue(rcode, "COMMITTEE2_POS")
      txtCOMMITTEE2_POS.Text = mF1281_701.COMMITTEE2_POS
      
      mF1281_701.COMMITTEE2_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE2_RES"))
      txtCOMMITTEE2_RES.Text = mF1281_701.COMMITTEE2_RES
      
      mF1281_701.COMMITTEE3_NAME = gSASc.SASDGetValue(rcode, "COMMITTEE3_NAME")
      txtCOMMITTEE3_NAME.Text = mF1281_701.COMMITTEE3_NAME
      
      mF1281_701.COMMITTEE3_POS = gSASc.SASDGetValue(rcode, "COMMITTEE3_POS")
      txtCOMMITTEE3_POS.Text = mF1281_701.COMMITTEE3_POS
      
      mF1281_701.COMMITTEE3_RES = Change_Data(gSASc.SASDGetValue(rcode, "COMMITTEE3_RES"))
      txtCOMMITTEE3_RES.Text = mF1281_701.COMMITTEE3_RES
      
      mF1281_701.F128_NO = gSASc.SASDGetValue(rcode, "F128_NO")
      txtF128_NO.Text = mF1281_701.F128_NO
      
      mF1281_701.F128_DATE = gSASc.SASDGetValue(rcode, "F128_DATE")
            
      If ChangeFormatDate(mF1281_701.F128_DATE) <> "" Then
         mskF128_DATE_P4.Text = ThaiDate(ChangeFormatDate(mF1281_701.F128_DATE))
      Else
         mskF128_DATE_P4.Text = ChangeFormatDate(mF1281_701.F128_DATE)
      End If
            
      mF1281_701.CONSIGN_LOC = gSASc.SASDGetValue(rcode, "CONSIGN_LOC")
      txtCONSIGN_LOC.Text = mF1281_701.CONSIGN_LOC
      
      '31/03/2548
      mF1281_701.JOURNAL_DATETIME = gSASc.SASDGetValue(rcode, "JOURNAL_DATETIME")
      If mF1281_701.JOURNAL_DATETIME <> "" Then
         mskCurrent_Date.Text = ThaiDate(mF1281_701.JOURNAL_DATETIME)
      Else
         mskCurrent_Date.Text = ""
      End If
      '31/03/2548
      
            
      '#################### OPTION #######################
      sDocCount = val(SASDGetValue(gSASc, rcode, "DOC_COUNT"))
      
      mF1281_701.F020_ID = ""
      mF1281_701.F020_NO = ""
      mF1281_701.F020_DATE = ""
      For i = 0 To sDocCount - 1
         If Len(mF1281_701.F020_ID) <> 0 Then mF1281_701.F020_ID = mF1281_701.F020_ID & ", "
         mF1281_701.F020_ID = mF1281_701.F020_ID & SASDGetValue_Array(gSASc, rcode, "F020_ID", i)
         
         If Len(mF1281_701.F020_NO) <> 0 Then mF1281_701.F020_NO = mF1281_701.F020_NO & ", "
         mF1281_701.F020_NO = mF1281_701.F020_NO & SASDGetValue_Array(gSASc, rcode, "F020_NO", i)
         
         If Len(mF1281_701.F020_DATE) <> 0 Then mF1281_701.F020_DATE = mF1281_701.F020_DATE & ", "
         mF1281_701.F020_DATE = mF1281_701.F020_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "F020_DATE", i))
      Next i
      
      If Len(mF1281_701.F020_ID) <> 0 Then
         txtNO.Text = mF1281_701.F020_NO
         txtFORM_TYPE.Text = "ใบขอเบิกข้ามศูนย์เครื่องจักรกล"
      End If
      
      If Len(mF1281_701.F020_DATE) <> 0 Then
         mskDATE_P6.Text = mF1281_701.F020_DATE
      End If
      
      If Len(mF1281_701.F020_ID) = 0 Then
         mF1281_701.PART_REQ_ID = ""
         mF1281_701.DOC_NO = ""
         mF1281_701.doc_date = ""
         For i = 0 To sDocCount - 1
            If Len(mF1281_701.PART_REQ_ID) <> 0 Then mF1281_701.PART_REQ_ID = mF1281_701.PART_REQ_ID & ", "
            mF1281_701.PART_REQ_ID = mF1281_701.PART_REQ_ID & SASDGetValue_Array(gSASc, rcode, "PART_REQ_ID", i)
            
            If Len(mF1281_701.DOC_NO) <> 0 Then mF1281_701.DOC_NO = mF1281_701.DOC_NO & ", "
            mF1281_701.DOC_NO = mF1281_701.DOC_NO & SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
            
            If Len(mF1281_701.doc_date) <> 0 Then mF1281_701.doc_date = mF1281_701.doc_date & ", "
            mF1281_701.doc_date = mF1281_701.doc_date & ThaiDate(SASDGetValue_Array(gSASc, rcode, "DOC_DATE", i))
         Next i
         
         If Len(mF1281_701.PART_REQ_ID) <> 0 Then
            txtFORM_TYPE.Text = "ใบเบิก"
            txtNO.Text = mF1281_701.DOC_NO
         End If
         
         If Len(mF1281_701.doc_date) <> 0 Then
            mskDATE_P6.Text = mF1281_701.doc_date
         End If
      End If
      
      If Len(mF1281_701.PART_REQ_ID) = 0 Then
         mF1281_701.SERVICE_PRIVATE_ID = ""
         mF1281_701.DOC_NO = ""
         mF1281_701.START_DATE = ""
         For i = 0 To sDocCount - 1
            If Len(mF1281_701.SERVICE_PRIVATE_ID) <> 0 Then mF1281_701.SERVICE_PRIVATE_ID = mF1281_701.SERVICE_PRIVATE_ID & ", "
            mF1281_701.SERVICE_PRIVATE_ID = mF1281_701.SERVICE_PRIVATE_ID & SASDGetValue_Array(gSASc, rcode, "SERVICE_PRIVATE_ID", i)
            
            If Len(mF1281_701.DOC_NO) <> 0 Then mF1281_701.DOC_NO = mF1281_701.DOC_NO & ", "
            mF1281_701.DOC_NO = mF1281_701.DOC_NO & SASDGetValue_Array(gSASc, rcode, "DOC_NO", i)
            
            If Len(mF1281_701.START_DATE) <> 0 Then mF1281_701.START_DATE = mF1281_701.START_DATE & ", "
            mF1281_701.START_DATE = mF1281_701.START_DATE & ThaiDate(SASDGetValue_Array(gSASc, rcode, "START_DATE", i))
         Next i
      
         If Len(mF1281_701.SERVICE_PRIVATE_ID) <> 0 Then
            txtFORM_TYPE.Text = "ใบบันทึกงานซ่อม"
            txtNO.Text = mF1281_701.DOC_NO
         End If
         
         If Len(mF1281_701.START_DATE) <> 0 Then
            mskDATE_P6.Text = mF1281_701.START_DATE
         End If
      End If
      
      '28/07/04
      mF1281_701.MOF_DOC_NO = gSASc.SASDGetValue(rcode, "MOF_DOC_NO")
      txtMOF_DOC_NO.Text = mF1281_701.MOF_DOC_NO
      
      mF1281_701.MOF_DOC_DATE = gSASc.SASDGetValue(rcode, "MOF_DOC_DATE")
      mF1281_701.MOF_DOC_DATE = ThaiDate(ChangeFormatDate(mF1281_701.MOF_DOC_DATE))
      mskMOF_DOC_DATE.Text = mF1281_701.MOF_DOC_DATE
      '28/07/04
      
      
      '################### END OPTION ######################
      
      mF1281_701.F1281_NO = gSASc.SASDGetValue(rcode, "F1281_NO")
      txtF1281_NO.Text = mF1281_701.F1281_NO
      lost_focus_f1281_no = Trim$(txtF1281_NO.Text)
      
      mF1281_701.F1281_DATE_P3 = gSASc.SASDGetValue(rcode, "F1281_DATE")
            
      If ChangeFormatDate(mF1281_701.F1281_DATE_P3) <> "" Then
         mskF1281_DATE_P3.Text = ThaiDate(ChangeFormatDate(mF1281_701.F1281_DATE_P3))
      Else
         mskF1281_DATE_P3.Text = ChangeFormatDate(mF1281_701.F1281_DATE_P3)
      End If
      
      
      mF1281_701.EXPIRE_DATE_P2 = gSASc.SASDGetValue(rcode, "EXPIRE_DATE")
            
      If ChangeFormatDate(mF1281_701.EXPIRE_DATE_P2) <> "" Then
         mskEXPIRE_DATE_P2.Text = ThaiDate(ChangeFormatDate(mF1281_701.EXPIRE_DATE_P2))
      Else
         mskEXPIRE_DATE_P2.Text = ChangeFormatDate(mF1281_701.EXPIRE_DATE_P2)
      End If
      
      mF1281_701.CONSIGNEE_NAME = gSASc.SASDGetValue(rcode, "CONSIGNEE_NAME")
      cboCONSIGNEE_NAME.Text = mF1281_701.CONSIGNEE_NAME
            
      mF1281_701.CONSIGNEE_POS = gSASc.SASDGetValue(rcode, "CONSIGNEE_POS")
      txtCONSIGNEE_POS.Text = mF1281_701.CONSIGNEE_POS
            
      mF1281_701.CONSIGNEE_DATE = gSASc.SASDGetValue(rcode, "CONSIGNEE_DATE")
      mF1281_701.CONSIGN_DATE = gSASc.SASDGetValue(rcode, "CONSIGN_DATE")
      
      If mF1281_701.CONSIGNEE_DATE <> "" And mF1281_701.CONSIGNEE_DATE <> "" Then
         If Trim$(cboCONSIGNEE_NAME.Text) <> "" And Trim$(txtCONSIGNEE_POS.Text) <> "" Then
            mskCONSIGNEE_DATE_P1.Text = ThaiDate(ChangeFormatDate(mF1281_701.CONSIGNEE_DATE))
         End If
      Else
         If Trim$(cboCONSIGNEE_NAME.Text) <> "" And Trim$(txtCONSIGNEE_POS.Text) <> "" Then
            mskCONSIGNEE_DATE_P1.Text = ThaiDate(ChangeFormatDate(mF1281_701.CONSIGN_DATE))
         End If
      End If
      
      mF1281_701.BUDGET_YEAR = gSASc.SASDGetValue(rcode, "BUDGET_YEAR")
      txtBUDGET_YEAR.Text = mF1281_701.BUDGET_YEAR
      
      mF1281_701.DESC1 = gSASc.SASDGetValue(rcode, "DESC_1")
      txtDESC1.Text = mF1281_701.DESC1
      
      mF1281_701.CODE1 = gSASc.SASDGetValue(rcode, "CODE_1")
      txtCODE1.Text = mF1281_701.CODE1
      
      mF1281_701.DESC2 = gSASc.SASDGetValue(rcode, "DESC_2")
      txtDESC2.Text = mF1281_701.DESC2
      
      mF1281_701.CODE2 = gSASc.SASDGetValue(rcode, "CODE_2")
      txtCODE2.Text = mF1281_701.CODE2
      
      mF1281_701.DESC3 = gSASc.SASDGetValue(rcode, "DESC_3")
      txtDESC3.Text = mF1281_701.DESC3
      
      mF1281_701.CODE3 = gSASc.SASDGetValue(rcode, "CODE_3")
      txtCODE3.Text = mF1281_701.CODE3
      
      mF1281_701.DESC4 = gSASc.SASDGetValue(rcode, "DESC_4")
      txtDESC4.Text = mF1281_701.DESC4
      
      mF1281_701.CODE4 = gSASc.SASDGetValue(rcode, "CODE_4")
      txtCODE4.Text = mF1281_701.CODE4
      
      mF1281_701.DESC5 = gSASc.SASDGetValue(rcode, "DESC_5")
      txtDESC5.Text = mF1281_701.DESC5
      
      mF1281_701.CODE5 = gSASc.SASDGetValue(rcode, "CODE_5")
      txtCODE5.Text = mF1281_701.CODE5
      
      mF1281_701.DESC6 = gSASc.SASDGetValue(rcode, "DESC_6")
      txtDESC6.Text = mF1281_701.DESC6
      
      mF1281_701.CODE6 = gSASc.SASDGetValue(rcode, "CODE_6")
      txtCODE6.Text = mF1281_701.CODE6
      
      mF1281_701.DESC7 = gSASc.SASDGetValue(rcode, "DESC_7")
      txtDESC7.Text = mF1281_701.DESC7
      
      mF1281_701.CODE7 = gSASc.SASDGetValue(rcode, "CODE_7")
      txtCODE7.Text = mF1281_701.CODE7
      
      mF1281_701.DESC8 = gSASc.SASDGetValue(rcode, "DESC_8")
      If Trim$(mF1281_701.DESC8) = "" Or Trim$(mF1281_701.DESC8) = "0" Or Trim$(mF1281_701.DESC8) = "0.00" Then
         txtDESC8.Text = ""
      Else
         txtDESC8.Text = Format_Number(Trim$(mF1281_701.DESC8), 2, True)
      End If
      
      mF1281_701.DESC9 = gSASc.SASDGetValue(rcode, "DESC_9")
      txtDESC9.Text = mF1281_701.DESC9
      
      mF1281_701.CODE9 = gSASc.SASDGetValue(rcode, "CODE_9")
      txtCODE9.Text = mF1281_701.CODE9
      
      mF1281_701.DESC10 = gSASc.SASDGetValue(rcode, "DESC_10")
      If Trim$(mF1281_701.DESC10) = "" Or Trim$(mF1281_701.DESC10) = "0" Then
         txtDESC10.Text = ""
      Else
         txtDESC10.Text = Format_Number(Trim$(mF1281_701.DESC10), 0, True)
      End If
      
      mF1281_701.APPR_SEQ = gSASc.SASDGetValue(rcode, "APPR_SEQ")
      txtAPPR_SEQ.Text = mF1281_701.APPR_SEQ
      
      mF1281_701.APPR_DATE = gSASc.SASDGetValue(rcode, "APPR_DATE")
            
      If ChangeFormatDate(mF1281_701.APPR_DATE) <> "" Then
         mskAPPR_DATE_P2.Text = ThaiDate(ChangeFormatDate(mF1281_701.APPR_DATE))
      Else
         mskAPPR_DATE_P2.Text = ChangeFormatDate(mF1281_701.APPR_DATE)
      End If
      
      mF1281_701.DOC_STATUS = gSASc.SASDGetValue(rcode, "DOC_STATUS")
      
      mF1281_701.CREATE_USER = gSASc.SASDGetValue(rcode, "CREATE_USER")
      txtCREATE_USER.Text = mF1281_701.CREATE_USER
      
      mF1281_701.CREATE_DATETIME = gSASc.SASDGetValue(rcode, "CREATE_DATETIME")
      txtCREATE_DATETIME.Text = ThaiDate(mF1281_701.CREATE_DATETIME)
      
      mF1281_701.UPDATE_USER = gSASc.SASDGetValue(rcode, "UPDATE_USER")
      txtUPDATE_USER.Text = mF1281_701.UPDATE_USER
      
      mF1281_701.UPDATE_DATETIME = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")
      txtUPDATE_DATETIME.Text = ThaiDate(mF1281_701.UPDATE_DATETIME)
      
      mF1281_701.CONSIGNEE_REMARK = gSASc.SASDGetValue(rcode, "REMARK")
      txtREMARK.Text = mF1281_701.CONSIGNEE_REMARK
      
      '########################## 02/12/2547
      mF1281_701.AMOUNT5 = gSASc.SASDGetValue(rcode, "AMOUNT_5")
      If CDbl_EX(mF1281_701.AMOUNT5) > 0 Then
         txtAMOUNT5.Text = Format_Number(Trim$(mF1281_701.AMOUNT5), 2, True)
      End If
      mF1281_701.AMOUNT6 = gSASc.SASDGetValue(rcode, "AMOUNT_6")
      If CDbl_EX(mF1281_701.AMOUNT6) > 0 Then
         txtAMOUNT6.Text = Format_Number(Trim$(mF1281_701.AMOUNT6), 2, True)
      End If
      mF1281_701.AMOUNT62 = gSASc.SASDGetValue(rcode, "AMOUNT_62")
      If CDbl_EX(mF1281_701.AMOUNT62) > 0 Then
         txtAMOUNT62.Text = Format_Number(Trim$(mF1281_701.AMOUNT62), 2, True)
      End If
      mF1281_701.AMOUNT7 = gSASc.SASDGetValue(rcode, "AMOUNT_7")
      If CDbl_EX(mF1281_701.AMOUNT7) > 0 Then
         txtAMOUNT7.Text = Format_Number(Trim$(mF1281_701.AMOUNT7), 2, True)
      End If
      mF1281_701.AMOUNT72 = gSASc.SASDGetValue(rcode, "AMOUNT_72")
      If CDbl_EX(mF1281_701.AMOUNT72) > 0 Then
         txtAMOUNT72.Text = Format_Number(Trim$(mF1281_701.AMOUNT72), 2, True)
      End If
      mF1281_701.AMOUNT73 = gSASc.SASDGetValue(rcode, "AMOUNT_73")
      If CDbl_EX(mF1281_701.AMOUNT73) > 0 Then
         txtAMOUNT73.Text = Format_Number(Trim$(mF1281_701.AMOUNT73), 2, True)
      End If
      mF1281_701.AMOUNT74 = gSASc.SASDGetValue(rcode, "AMOUNT_74")
      If CDbl_EX(mF1281_701.AMOUNT74) > 0 Then
         txtAMOUNT74.Text = Format_Number(Trim$(mF1281_701.AMOUNT74), 2, True)
      End If
      
      mF1281_701.DESC62 = gSASc.SASDGetValue(rcode, "DESC_62")
      txtDESC62.Text = mF1281_701.DESC62
      mF1281_701.DESC72 = gSASc.SASDGetValue(rcode, "DESC_72")
      txtDESC72.Text = mF1281_701.DESC72
      mF1281_701.DESC73 = gSASc.SASDGetValue(rcode, "DESC_73")
      txtDESC73.Text = mF1281_701.DESC73
      mF1281_701.DESC74 = gSASc.SASDGetValue(rcode, "DESC_74")
      txtDESC74.Text = mF1281_701.DESC74
      
      mF1281_701.CODE62 = gSASc.SASDGetValue(rcode, "CODE_62")
      txtCODE62.Text = mF1281_701.CODE62
      mF1281_701.CODE72 = gSASc.SASDGetValue(rcode, "CODE_72")
      txtCODE72.Text = mF1281_701.CODE72
      mF1281_701.CODE73 = gSASc.SASDGetValue(rcode, "CODE_73")
      txtCODE73.Text = mF1281_701.CODE73
      mF1281_701.CODE74 = gSASc.SASDGetValue(rcode, "CODE_74")
      txtCODE74.Text = mF1281_701.CODE74
      
'DELETE 6/1/2011
'      chkFineFlag.value = vbUnchecked
'      fraFine.Visible = False
'      txtFINE_AMOUNT.Text = ""
'      txtFINE_REMARK.Text = ""
'      If Validate_Date(mskCONSIGNEE_DATE_P1.Text, True) Then
'         If Validate_Date(mskEXPIRE_DATE_P2.Text, True) Then
'            If DateCompare(Trim$(mskCONSIGNEE_DATE_P1.Text), Trim$(mskEXPIRE_DATE_P2.Text)) < 0 Then
'               mF1281_701.FINE_FLAG = gSaSc.SASDGetValue(rcode, "FINE_FLAG")
'               If mF1281_701.FINE_FLAG = "Y" Then
'                  chkFineFlag.value = vbChecked
'               Else
'                  chkFineFlag.value = vbUnchecked
'               End If
'               mF1281_701.FINE_AMOUNT = gSaSc.SASDGetValue(rcode, "FINE_AMOUNT")
'               txtFINE_AMOUNT.Text = mF1281_701.FINE_AMOUNT
'               mF1281_701.FINE_REMARK = gSaSc.SASDGetValue(rcode, "FINE_REMARK")
'               txtFINE_REMARK.Text = mF1281_701.FINE_REMARK
'               fraFine.Visible = True
'            End If
'         End If
'      End If
      '########################## 02/12/2547
      
      mF1281_701.FINE_FLAG = gSASc.SASDGetValue(rcode, "FINE_FLAG")
      mF1281_701.FINE_AMOUNT = gSASc.SASDGetValue(rcode, "FINE_AMOUNT")
      mF1281_701.FINE_REMARK = gSASc.SASDGetValue(rcode, "FINE_REMARK")
      
      mF1281_701.NEW_FLAG = gSASc.SASDGetValue(rcode, "NEW_FLAG")
      mF1281_701.PLAN_CODE = gSASc.SASDGetValue(rcode, "PLAN_CODE")
      mF1281_701.PLAN_NAME = gSASc.SASDGetValue(rcode, "PLAN_NAME")
      mF1281_701.FUND_CODE = gSASc.SASDGetValue(rcode, "FUND_CODE")
      mF1281_701.MONEY_CODE = gSASc.SASDGetValue(rcode, "MONEY_CODE")
      mF1281_701.RELATE_BUDGET_CODE = gSASc.SASDGetValue(rcode, "RELATE_BUDGET_CODE")
      mF1281_701.ACT_CODE = gSASc.SASDGetValue(rcode, "ACT_CODE")
      mF1281_701.ACT_NAME = gSASc.SASDGetValue(rcode, "ACT_NAME")
      mF1281_701.BUDGET_CODE = gSASc.SASDGetValue(rcode, "BUDGET_CODE")
      mF1281_701.BUDGET_NAME = gSASc.SASDGetValue(rcode, "BUDGET_NAME")
      mF1281_701.FUND_RESERVE_NO = gSASc.SASDGetValue(rcode, "FUND_RESERVE_NO")
      mF1281_701.amount = gSASc.SASDGetValue(rcode, "AMOUNT")
      mF1281_701.GF_NO = gSASc.SASDGetValue(rcode, "GF_NO")
      mF1281_701.GF_DATE = gSASc.SASDGetValue(rcode, "GF_DATE")
      mF1281_701.PO_NO = gSASc.SASDGetValue(rcode, "PO_NO")
      
      
      mF1281_701.FINE_STATUS = gSASc.SASDGetValue(rcode, "FINE_STATUS")
      mF1281_701.DEBIT_STATUS = gSASc.SASDGetValue(rcode, "DEBIT_STATUS")
      mF1281_701.F140_ID = gSASc.SASDGetValue(rcode, "F140_ID")
      mF1281_701.F140_NO = gSASc.SASDGetValue(rcode, "F140_NO")
      mF1281_701.F140_DATE = gSASc.SASDGetValue(rcode, "F140_DATE")
      mF1281_701.F143_ID = gSASc.SASDGetValue(rcode, "F143_ID")
      mF1281_701.F143_NO = gSASc.SASDGetValue(rcode, "F143_NO")
      mF1281_701.F143_DATE = gSASc.SASDGetValue(rcode, "F143_DATE")
      
      mF1281_701.SUPPLIER_ID = SASDGetValue(gSASc, rcode, "SUPPLIER_ID")
      mF1281_701.SUPPLIER_CODE = SASDGetValue(gSASc, rcode, "SUPPLIER_CODE")
      mF1281_701.SUPPLIER_NAME = SASDGetValue(gSASc, rcode, "SUPPLIER_NAME")
      
      mAccImplementFlag = SmartIIf(SASDGetValue(gSASc, rcode, "ACC_IMPLEMENT_FLAG") = "Y", True, False)
      
      txtBUDGET_YEAR2.Text = mF1281_701.BUDGET_YEAR
      txtPLAN_CODE.Text = mF1281_701.PLAN_CODE
      txtPLAN_NAME.Text = mF1281_701.PLAN_NAME
      txtFUND_CODE.Text = mF1281_701.FUND_CODE
      txtMONEY_CODE.Text = mF1281_701.MONEY_CODE
      txtACT_CODE.Text = mF1281_701.ACT_CODE
      txtACT_NAME.Text = mF1281_701.ACT_NAME
      txtBUDGET_CODE.Text = mF1281_701.BUDGET_CODE
      txtBUDGET_NAME.Text = mF1281_701.BUDGET_NAME
      txtFUND_RESERVE_NO.Text = mF1281_701.FUND_RESERVE_NO
      txtAMOUNT.Text = ""
      If CDbl_EX(mF1281_701.amount) > 0 Then
         txtAMOUNT.Text = Format_Number(Trim$(mF1281_701.amount), 2, True)
      End If
      txtGF_NO.Text = mF1281_701.GF_NO
      If ChangeFormatDate(mF1281_701.GF_DATE) <> "" Then
         mskGF_DATE.Text = ThaiDate(ChangeFormatDate(mF1281_701.GF_DATE))
      Else
         mskGF_DATE.Text = ChangeFormatDate(mF1281_701.GF_DATE)
      End If
      txtPO_NO.Text = mF1281_701.PO_NO
      
      If mF1281_701.FINE_FLAG = "Y" Then
         chkFINE_FLAG.value = vbChecked
      Else
         chkFINE_FLAG.value = vbUnchecked
      End If
      If ChangeFormatDate(mF1281_701.F140_DATE) <> "" Then
         mskF140_DATE.Text = ThaiDate(ChangeFormatDate(mF1281_701.F140_DATE))
      Else
         mskF140_DATE.Text = ChangeFormatDate(mF1281_701.F140_DATE)
      End If
      If ChangeFormatDate(mF1281_701.F143_DATE) <> "" Then
         mskF143_DATE.Text = ThaiDate(ChangeFormatDate(mF1281_701.F143_DATE))
      Else
         mskF143_DATE.Text = ChangeFormatDate(mF1281_701.F143_DATE)
      End If
      txtFINE_AMOUNT.Text = ""
      If CDbl_EX(mF1281_701.FINE_AMOUNT) > 0 Then
         txtFINE_AMOUNT.Text = Format_Number(Trim$(mF1281_701.FINE_AMOUNT), 2, True)
      End If
      
      If mF1281_701.NEW_FLAG = "Y" Then
         pnlDetailOld.Visible = False
         pnlDetailNew.Visible = True
      Else
         pnlDetailOld.Visible = True
         pnlDetailNew.Visible = False
      End If
      
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function ChangeFormatDate(ByVal strTEMP As String) As String
On Error GoTo ErrHandle

   If Trim$(strTEMP) <> "" Then
      ChangeFormatDate = Trim$(strTEMP)
   Else
      ChangeFormatDate = ""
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Screen.MousePointer = vbDefault
   Set mLock = Nothing
   Set frmEMSS701 = Nothing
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





Private Sub mskCONSIGNEE_DATE_P1_Change()
On Error Resume Next
   If ScreenMode = "Accept" And iMode = Edit Then
'DELETE 6/1/2011
'      If Len(Trim$(mskCONSIGNEE_DATE_P1.Text)) > 0 Then
'         If Validate_Date(mskCONSIGNEE_DATE_P1.Text, True) Then
'            'Date is valid
'            If DateCompare(Trim$(mskCONSIGNEE_DATE_P1.Text), Trim$(mskEXPIRE_DATE_P2.Text)) < 0 Then
'               If Not fraFine.Visible Then
'                  fraFine.Visible = True
'               End If
'               Exit Sub
'            End If
'         End If
'      End If
'      'Date is invalid
'      If fraFine.Visible Then
'         fraFine.Visible = False
'      End If
   End If
End Sub

Private Sub mskCONSIGNEE_DATE_P1_GotFocus()
On Error GoTo ErrHandle
If mskCONSIGNEE_DATE_P1.Text <> gConstMskDate Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskCONSIGNEE_DATE_P1)
   End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "mskCONSIGNEE_DATE_P1_GotFocus")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle
  
   If index = 0 Then
      Frame4.Visible = False
      Frame5.Visible = True
   ElseIf index = 1 Then
      Frame4.Visible = True
      Frame5.Visible = False
   End If
   
   num_current_tab = index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCONSIGNEE_POS_GotFocus()
On Error GoTo ErrHandle
   If txtCONSIGNEE_POS.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtCONSIGNEE_POS)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCONSIGNEE_POS_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF1281_NO_Change()
On Error GoTo ErrHandle

   If Trim$(lost_focus_f1281_no) <> "" Then
         lost_focus_f1281_no = ""
         mOld_Doc_no = ""
         'Call ClearField
         Call ClearField_Except("txtF1281_NO")
         Call CLEAROLD
         Call Clear_mF1281_701
         iMode = Initial
         Call SetMode(Me, iMode)
         Call SetButton(iMode)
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

Private Sub txtF1281_NO_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 And iMode <> Edit And iMode <> Add Then
      
         If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then
            GoTo BEFORE_EXIT
         End If
      
         If Trim$(txtF1281_NO.Text) = "" Then
               iMode = Initial
               Call ClearField
               Call CLEAROLD
               Call Clear_mF1281_701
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
                   Call ClearField_Except("txtF1281_NO")
                   Call CLEAROLD
                   Call Clear_mF1281_701
                   mLock.UnlockUI
                   If txtF1281_NO.Enabled And txtF1281_NO.Visible Then
                      txtF1281_NO.SetFocus
                   End If
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   mOld_Doc_no = ""
                   GoTo BEFORE_EXIT
                Else
                   lost_focus_f1281_no = Trim$(txtF1281_NO.Text)
                   If Trim$(cboCONSIGNEE_NAME.Text) = "" And Trim$(txtCONSIGNEE_POS.Text) = "" Then
                      ScreenMode = "Accept"
                   Else
                      ScreenMode = "Except"
                   End If
                   iMode = Ready
                   Call SetMode(Me, iMode)
                   Call SetButton(iMode)
                   'Call LoadData
                   'Call SelectData
                End If
                
                mOld_Doc_no = Trim$(txtF1281_NO.Text)
            End If
         End If
      End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF1281_NO_KeyPress")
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

Private Sub Clear_mF1281_701()
On Error GoTo ErrHandle

   mF1281_701.F128_ID = ""
   mF1281_701.Org_ID = ""
   mF1281_701.Org_Code = ""
   mF1281_701.Org_Name = ""
   mF1281_701.BUDGET_TYPE = ""
   mF1281_701.F101_ID = ""
   mF1281_701.F101_NO = ""
   mF1281_701.F101_DATE = ""
   mF1281_701.Req_Type = ""
   mF1281_701.PROCURE_TYPE = ""
   mF1281_701.PROCURE_METHOD = ""
   mF1281_701.COMMITTEE1_NAME = ""
   mF1281_701.COMMITTEE1_POS = ""
   mF1281_701.COMMITTEE1_RES = ""
   mF1281_701.COMMITTEE2_NAME = ""
   mF1281_701.COMMITTEE2_POS = ""
   mF1281_701.COMMITTEE2_RES = ""
   mF1281_701.COMMITTEE3_NAME = ""
   mF1281_701.COMMITTEE3_POS = ""
   mF1281_701.COMMITTEE3_RES = ""
   mF1281_701.F128_NO = ""
   mF1281_701.F128_DATE = ""
   mF1281_701.CONSIGN_LOC = ""
   mF1281_701.F020_ID = ""
   mF1281_701.F020_NO = ""
   mF1281_701.F020_DATE = ""
   mF1281_701.PART_TYPE = ""
   mF1281_701.PART_REQ_ID = ""
   mF1281_701.DOC_NO = ""
   mF1281_701.doc_date = ""
   mF1281_701.SERVICE_PRIVATE_ID = ""
   mF1281_701.DOC_NO = ""
   mF1281_701.START_DATE = ""
   mF1281_701.F1281_NO = ""
   mF1281_701.F1281_DATE_P3 = ""
   mF1281_701.EXPIRE_DATE_P2 = ""
   mF1281_701.CONSIGNEE_NAME = ""
   mF1281_701.CONSIGNEE_POS = ""
   mF1281_701.CONSIGNEE_DATE = ""
   mF1281_701.CONSIGN_DATE = ""
   mF1281_701.BUDGET_YEAR = ""
   mF1281_701.DESC1 = ""
   mF1281_701.CODE1 = ""
   mF1281_701.DESC2 = ""
   mF1281_701.CODE2 = ""
   mF1281_701.DESC3 = ""
   mF1281_701.CODE3 = ""
   mF1281_701.DESC4 = ""
   mF1281_701.CODE4 = ""
   mF1281_701.DESC5 = ""
   mF1281_701.CODE5 = ""
   mF1281_701.DESC6 = ""
   mF1281_701.CODE6 = ""
   mF1281_701.DESC7 = ""
   mF1281_701.CODE7 = ""
   mF1281_701.DESC8 = ""
   mF1281_701.DESC9 = ""
   mF1281_701.CODE9 = ""
   mF1281_701.DESC10 = ""
   mF1281_701.APPR_SEQ = ""
   mF1281_701.APPR_DATE = ""
   mF1281_701.DOC_STATUS = ""
   mF1281_701.CREATE_USER = ""
   mF1281_701.CREATE_DATETIME = ""
   mF1281_701.UPDATE_USER = ""
   mF1281_701.UPDATE_DATETIME = ""
   
   mF1281_701.MOF_DOC_NO = ""
   mF1281_701.MOF_DOC_DATE = ""
   
   mF1281_701.AMOUNT5 = ""
   mF1281_701.AMOUNT6 = ""
   mF1281_701.AMOUNT62 = ""
   mF1281_701.AMOUNT7 = ""
   mF1281_701.AMOUNT72 = ""
   mF1281_701.AMOUNT73 = ""
   mF1281_701.AMOUNT74 = ""
   
   mF1281_701.DESC62 = ""
   mF1281_701.DESC72 = ""
   mF1281_701.DESC73 = ""
   mF1281_701.DESC74 = ""
    
   mF1281_701.CODE62 = ""
   mF1281_701.CODE72 = ""
   mF1281_701.CODE73 = ""
   mF1281_701.CODE74 = ""
   
   mF1281_701.JOURNAL_DATETIME = ""
   
   mF1281_701.FINE_FLAG = ""
   mF1281_701.FINE_AMOUNT = ""
   mF1281_701.FINE_REMARK = ""
   
   mF1281_701.NEW_FLAG = ""
   mF1281_701.PLAN_CODE = ""
   mF1281_701.PLAN_NAME = ""
   mF1281_701.FUND_CODE = ""
   mF1281_701.MONEY_CODE = ""
   mF1281_701.RELATE_BUDGET_CODE = ""
   mF1281_701.ACT_CODE = ""
   mF1281_701.ACT_NAME = ""
   mF1281_701.BUDGET_CODE = ""
   mF1281_701.BUDGET_NAME = ""
   mF1281_701.FUND_RESERVE_NO = ""
   mF1281_701.amount = ""
   mF1281_701.GF_NO = ""
   mF1281_701.GF_DATE = ""
   mF1281_701.PO_NO = ""
   mF1281_701.FINE_STATUS = ""
   mF1281_701.DEBIT_STATUS = ""
   
   mF1281_701.F140_ID = ""
   mF1281_701.F140_NO = ""
   mF1281_701.F140_DATE = ""
   mF1281_701.F143_ID = ""
   mF1281_701.F143_NO = ""
   mF1281_701.F143_DATE = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear_mF1281_701")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld_mF1281_701()
On Error GoTo ErrHandle

   OldmF1281_701.F128_ID = mF1281_701.F128_ID
   OldmF1281_701.Org_ID = mF1281_701.Org_ID
   OldmF1281_701.Org_Code = mF1281_701.Org_Code
   OldmF1281_701.Org_Name = mF1281_701.Org_Name
   OldmF1281_701.BUDGET_TYPE = mF1281_701.BUDGET_TYPE
   OldmF1281_701.F101_ID = mF1281_701.F101_ID
   OldmF1281_701.F101_NO = mF1281_701.F101_NO
   OldmF1281_701.F101_DATE = mF1281_701.F101_DATE
   OldmF1281_701.Req_Type = mF1281_701.Req_Type
   OldmF1281_701.PROCURE_TYPE = mF1281_701.PROCURE_TYPE
   
   OldmF1281_701.PROCURE_METHOD = mF1281_701.PROCURE_METHOD
   OldmF1281_701.COMMITTEE1_NAME = mF1281_701.COMMITTEE1_NAME
   OldmF1281_701.COMMITTEE1_POS = mF1281_701.COMMITTEE1_POS
   OldmF1281_701.COMMITTEE1_RES = mF1281_701.COMMITTEE1_RES
   OldmF1281_701.COMMITTEE2_NAME = mF1281_701.COMMITTEE2_NAME
   OldmF1281_701.COMMITTEE2_POS = mF1281_701.COMMITTEE2_POS
   OldmF1281_701.COMMITTEE2_RES = mF1281_701.COMMITTEE2_RES
   OldmF1281_701.COMMITTEE3_NAME = mF1281_701.COMMITTEE3_NAME
   OldmF1281_701.COMMITTEE3_POS = mF1281_701.COMMITTEE3_POS
   OldmF1281_701.COMMITTEE3_RES = mF1281_701.COMMITTEE3_RES
   
   OldmF1281_701.F128_NO = mF1281_701.F128_NO
   OldmF1281_701.F128_DATE = mF1281_701.F128_DATE
   OldmF1281_701.CONSIGN_LOC = mF1281_701.CONSIGN_LOC
   OldmF1281_701.F020_ID = mF1281_701.F020_ID
   OldmF1281_701.F020_NO = mF1281_701.F020_NO
   OldmF1281_701.F020_DATE = mF1281_701.F020_DATE
   OldmF1281_701.PART_TYPE = mF1281_701.PART_TYPE
   OldmF1281_701.PART_REQ_ID = mF1281_701.PART_REQ_ID
   OldmF1281_701.DOC_NO = mF1281_701.DOC_NO
   OldmF1281_701.doc_date = mF1281_701.doc_date
   
   OldmF1281_701.SERVICE_PRIVATE_ID = mF1281_701.SERVICE_PRIVATE_ID
   OldmF1281_701.DOC_NO = mF1281_701.DOC_NO
   OldmF1281_701.START_DATE = mF1281_701.START_DATE
   OldmF1281_701.F1281_NO = mF1281_701.F1281_NO
   OldmF1281_701.F1281_DATE_P3 = mF1281_701.F1281_DATE_P3
   OldmF1281_701.EXPIRE_DATE_P2 = mF1281_701.EXPIRE_DATE_P2
   OldmF1281_701.CONSIGNEE_NAME = mF1281_701.CONSIGNEE_NAME
   OldmF1281_701.CONSIGNEE_POS = mF1281_701.CONSIGNEE_POS
   OldmF1281_701.CONSIGNEE_DATE = mF1281_701.CONSIGNEE_DATE
   OldmF1281_701.CONSIGN_DATE = mF1281_701.CONSIGN_DATE
   OldmF1281_701.BUDGET_YEAR = mF1281_701.BUDGET_YEAR
   
   OldmF1281_701.DESC1 = mF1281_701.DESC1
   OldmF1281_701.CODE1 = mF1281_701.CODE1
   OldmF1281_701.DESC2 = mF1281_701.DESC2
   OldmF1281_701.CODE2 = mF1281_701.CODE2
   OldmF1281_701.DESC3 = mF1281_701.DESC3
   OldmF1281_701.CODE3 = mF1281_701.CODE3
   OldmF1281_701.DESC4 = mF1281_701.DESC4
   OldmF1281_701.CODE4 = mF1281_701.CODE4
   OldmF1281_701.DESC5 = mF1281_701.DESC5
   OldmF1281_701.CODE5 = mF1281_701.CODE5
   
   OldmF1281_701.DESC6 = mF1281_701.DESC6
   OldmF1281_701.CODE6 = mF1281_701.CODE6
   OldmF1281_701.DESC7 = mF1281_701.DESC7
   OldmF1281_701.CODE7 = mF1281_701.CODE7
   
   OldmF1281_701.DESC8 = mF1281_701.DESC8
   OldmF1281_701.DESC9 = mF1281_701.DESC9
   OldmF1281_701.CODE9 = mF1281_701.CODE9
   OldmF1281_701.DESC10 = mF1281_701.DESC10
   
   OldmF1281_701.APPR_SEQ = mF1281_701.APPR_SEQ
   OldmF1281_701.APPR_DATE = mF1281_701.APPR_DATE
   OldmF1281_701.CREATE_USER = mF1281_701.CREATE_USER
   OldmF1281_701.CREATE_DATETIME = mF1281_701.CREATE_DATETIME
   OldmF1281_701.UPDATE_USER = mF1281_701.UPDATE_USER
   
   OldmF1281_701.UPDATE_DATETIME = mF1281_701.UPDATE_DATETIME
   
   OldmF1281_701.SUPPLIER_ID = mF1281_701.SUPPLIER_ID
   OldmF1281_701.SUPPLIER_CODE = mF1281_701.SUPPLIER_CODE
   OldmF1281_701.SUPPLIER_NAME = mF1281_701.SUPPLIER_NAME
   OldmF1281_701.DOC_STATUS = mF1281_701.DOC_STATUS
   OldmF1281_701.VAT_TYPE = mF1281_701.VAT_TYPE
   OldmF1281_701.VAT_RATE = mF1281_701.VAT_RATE
   
   OldmF1281_701.MOF_DOC_NO = mF1281_701.MOF_DOC_NO
   OldmF1281_701.MOF_DOC_DATE = mF1281_701.MOF_DOC_DATE
   
   OldmF1281_701.AMOUNT5 = mF1281_701.AMOUNT5
   OldmF1281_701.AMOUNT6 = mF1281_701.AMOUNT6
   OldmF1281_701.AMOUNT62 = mF1281_701.AMOUNT62
   OldmF1281_701.AMOUNT7 = mF1281_701.AMOUNT7
   OldmF1281_701.AMOUNT72 = mF1281_701.AMOUNT72
   OldmF1281_701.AMOUNT73 = mF1281_701.AMOUNT73
   OldmF1281_701.AMOUNT74 = mF1281_701.AMOUNT74
   
   OldmF1281_701.DESC62 = mF1281_701.DESC62
   OldmF1281_701.DESC72 = mF1281_701.DESC72
   OldmF1281_701.DESC73 = mF1281_701.DESC73
   OldmF1281_701.DESC74 = mF1281_701.DESC74
    
   OldmF1281_701.CODE62 = mF1281_701.CODE62
   OldmF1281_701.CODE72 = mF1281_701.CODE72
   OldmF1281_701.CODE73 = mF1281_701.CODE73
   OldmF1281_701.CODE74 = mF1281_701.CODE74

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld_mF1281_701")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GetOld_mF1281_701()
On Error GoTo ErrHandle

   mF1281_701.F128_ID = OldmF1281_701.F128_ID
   mF1281_701.Org_ID = OldmF1281_701.Org_ID
   mF1281_701.Org_Code = OldmF1281_701.Org_Code
   mF1281_701.Org_Name = OldmF1281_701.Org_Name
   mF1281_701.BUDGET_TYPE = OldmF1281_701.BUDGET_TYPE
   mF1281_701.F101_ID = OldmF1281_701.F101_ID
   mF1281_701.F101_NO = OldmF1281_701.F101_NO
   mF1281_701.F101_DATE = OldmF1281_701.F101_DATE
   mF1281_701.Req_Type = OldmF1281_701.Req_Type
   mF1281_701.PROCURE_TYPE = OldmF1281_701.PROCURE_TYPE
   
   mF1281_701.PROCURE_METHOD = OldmF1281_701.PROCURE_METHOD
   mF1281_701.COMMITTEE1_NAME = OldmF1281_701.COMMITTEE1_NAME
   mF1281_701.COMMITTEE1_POS = OldmF1281_701.COMMITTEE1_POS
   mF1281_701.COMMITTEE1_RES = OldmF1281_701.COMMITTEE1_RES
   mF1281_701.COMMITTEE2_NAME = OldmF1281_701.COMMITTEE2_NAME
   mF1281_701.COMMITTEE2_POS = OldmF1281_701.COMMITTEE2_POS
   mF1281_701.COMMITTEE2_RES = OldmF1281_701.COMMITTEE2_RES
   mF1281_701.COMMITTEE3_NAME = OldmF1281_701.COMMITTEE3_NAME
   mF1281_701.COMMITTEE3_POS = OldmF1281_701.COMMITTEE3_POS
   mF1281_701.COMMITTEE3_RES = OldmF1281_701.COMMITTEE3_RES
   
   mF1281_701.F128_NO = OldmF1281_701.F128_NO
   mF1281_701.F128_DATE = OldmF1281_701.F128_DATE
   mF1281_701.CONSIGN_LOC = OldmF1281_701.CONSIGN_LOC
   mF1281_701.F020_ID = OldmF1281_701.F020_ID
   mF1281_701.F020_NO = OldmF1281_701.F020_NO
   mF1281_701.F020_DATE = OldmF1281_701.F020_DATE
   mF1281_701.PART_TYPE = OldmF1281_701.PART_TYPE
   mF1281_701.PART_REQ_ID = OldmF1281_701.PART_REQ_ID
   mF1281_701.DOC_NO = OldmF1281_701.DOC_NO
   mF1281_701.doc_date = OldmF1281_701.doc_date
   
   mF1281_701.SERVICE_PRIVATE_ID = OldmF1281_701.SERVICE_PRIVATE_ID
   mF1281_701.DOC_NO = OldmF1281_701.DOC_NO
   mF1281_701.START_DATE = OldmF1281_701.START_DATE
   mF1281_701.F1281_NO = OldmF1281_701.F1281_NO
   mF1281_701.F1281_DATE_P3 = OldmF1281_701.F1281_DATE_P3
   mF1281_701.EXPIRE_DATE_P2 = OldmF1281_701.EXPIRE_DATE_P2
   mF1281_701.CONSIGNEE_NAME = OldmF1281_701.CONSIGNEE_NAME
   mF1281_701.CONSIGNEE_POS = OldmF1281_701.CONSIGNEE_POS
   mF1281_701.CONSIGNEE_DATE = OldmF1281_701.CONSIGNEE_DATE
   mF1281_701.CONSIGN_DATE = OldmF1281_701.CONSIGN_DATE
   mF1281_701.BUDGET_YEAR = OldmF1281_701.BUDGET_YEAR
   
   mF1281_701.DESC1 = OldmF1281_701.DESC1
   mF1281_701.CODE1 = OldmF1281_701.CODE1
   mF1281_701.DESC2 = OldmF1281_701.DESC2
   mF1281_701.CODE2 = OldmF1281_701.CODE2
   mF1281_701.DESC3 = OldmF1281_701.DESC3
   mF1281_701.CODE3 = OldmF1281_701.CODE3
   mF1281_701.DESC4 = OldmF1281_701.DESC4
   mF1281_701.CODE4 = OldmF1281_701.CODE4
   mF1281_701.DESC5 = OldmF1281_701.DESC5
   mF1281_701.CODE5 = OldmF1281_701.CODE5
   
   mF1281_701.DESC6 = OldmF1281_701.DESC6
   mF1281_701.CODE6 = OldmF1281_701.CODE6
   mF1281_701.DESC7 = OldmF1281_701.DESC7
   mF1281_701.CODE7 = OldmF1281_701.CODE7
   
   mF1281_701.DESC8 = OldmF1281_701.DESC8
   mF1281_701.DESC9 = OldmF1281_701.DESC9
   mF1281_701.CODE9 = OldmF1281_701.CODE9
   mF1281_701.DESC10 = OldmF1281_701.DESC10
   
   mF1281_701.APPR_SEQ = OldmF1281_701.APPR_SEQ
   mF1281_701.APPR_DATE = OldmF1281_701.APPR_DATE
   mF1281_701.DOC_STATUS = OldmF1281_701.DOC_STATUS
   mF1281_701.CREATE_USER = OldmF1281_701.CREATE_USER
   mF1281_701.CREATE_DATETIME = OldmF1281_701.CREATE_DATETIME
   mF1281_701.UPDATE_USER = OldmF1281_701.UPDATE_USER
   
   mF1281_701.UPDATE_DATETIME = OldmF1281_701.UPDATE_DATETIME
   
   mF1281_701.SUPPLIER_ID = OldmF1281_701.SUPPLIER_ID
   mF1281_701.SUPPLIER_CODE = OldmF1281_701.SUPPLIER_CODE
   mF1281_701.SUPPLIER_NAME = OldmF1281_701.SUPPLIER_NAME
   mF1281_701.VAT_TYPE = OldmF1281_701.VAT_TYPE
   mF1281_701.VAT_RATE = OldmF1281_701.VAT_RATE
   
   mF1281_701.MOF_DOC_NO = OldmF1281_701.MOF_DOC_NO
   mF1281_701.MOF_DOC_DATE = OldmF1281_701.MOF_DOC_DATE
   
   mF1281_701.AMOUNT5 = OldmF1281_701.AMOUNT5
   mF1281_701.AMOUNT6 = OldmF1281_701.AMOUNT6
   mF1281_701.AMOUNT62 = OldmF1281_701.AMOUNT62
   mF1281_701.AMOUNT7 = OldmF1281_701.AMOUNT7
   mF1281_701.AMOUNT72 = OldmF1281_701.AMOUNT72
   mF1281_701.AMOUNT73 = OldmF1281_701.AMOUNT73
   mF1281_701.AMOUNT74 = OldmF1281_701.AMOUNT74
   
   mF1281_701.DESC62 = OldmF1281_701.DESC62
   mF1281_701.DESC72 = OldmF1281_701.DESC72
   mF1281_701.DESC73 = OldmF1281_701.DESC73
   mF1281_701.DESC74 = OldmF1281_701.DESC74
    
   mF1281_701.CODE62 = OldmF1281_701.CODE62
   mF1281_701.CODE72 = OldmF1281_701.CODE72
   mF1281_701.CODE73 = OldmF1281_701.CODE73
   mF1281_701.CODE74 = OldmF1281_701.CODE74

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld_mF1281_701")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SAVEOLD()
On Error GoTo ErrHandle
   

   OldcboCONSIGNEE_NAME = cboCONSIGNEE_NAME.Text
   OldtxtCONSIGNEE_POS = txtCONSIGNEE_POS.Text
   OldmskCONSIGNEE_DATE_P1 = mskCONSIGNEE_DATE_P1.Text
   OldtxtREMARK = txtREMARK.Text
   
   OldtxtMOF_DOC_NO = txtMOF_DOC_NO.Text
   OldmskMOF_DOC_DATE = mskMOF_DOC_DATE.Text

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GETOLD()
On Error GoTo ErrHandle

   cboCONSIGNEE_NAME.Text = OldcboCONSIGNEE_NAME
   txtCONSIGNEE_POS.Text = OldtxtCONSIGNEE_POS
   mskCONSIGNEE_DATE_P1.Text = OldmskCONSIGNEE_DATE_P1
   txtREMARK.Text = OldtxtREMARK
   
   txtMOF_DOC_NO.Text = OldtxtMOF_DOC_NO
   mskMOF_DOC_DATE.Text = OldmskMOF_DOC_DATE

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CLEAROLD()
On Error GoTo ErrHandle

   
   OldcboCONSIGNEE_NAME = ""
   OldtxtCONSIGNEE_POS = ""
   OldmskCONSIGNEE_DATE_P1 = gConstMskDate
   OldtxtREMARK = ""
     
   OldtxtMOF_DOC_NO = ""
   OldmskMOF_DOC_DATE = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearOld")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle

   MySaveClick = False
   If Not ValidateData Then GoTo BEFORE_EXIT
        
   Select Case ScreenMode
      Case "Accept"
         If Not AcceptData Then
            GoTo BEFORE_EXIT
         Else
            cmdAccept.Enabled = False
         End If
      Case "Except"
         If Not ExceptData Then
            GoTo BEFORE_EXIT
         Else
            cboCONSIGNEE_NAME.Locked = False
            cboCONSIGNEE_NAME.Text = ""
            cboCONSIGNEE_NAME.Locked = True
            txtCONSIGNEE_POS.Locked = False
            txtCONSIGNEE_POS.Text = ""
            txtCONSIGNEE_POS.Locked = False
            mskCONSIGNEE_DATE_P1.Text = gConstMskDate
            mskCurrent_Date.Text = ""
            cmdExcept.Enabled = False
         End If
   End Select
   MySaveClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

'#################################### AcceptData ##########################################'
Private Function AcceptData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgThai As String
Dim pMsgDetail As String
Dim i As Long
Dim j As Long
Dim lRows As Long

Dim sF128_ID As String
Dim sF020_ID As String
Dim sORG_ID As String
Dim sCONSIGNEE_NAME As String
Dim sCONSIGNEE_POS As String
Dim sCONSIGNEE_DATE As String
Dim sREMARK As String
Dim sBUDGET_TYPE As String
Dim sUSER_NAME As String
Dim sService_option As String
Dim sFINE_FLAG As String
Dim sFINE_AMOUNT As String
Dim sFINE_REMARK As String

'Dim sMOF_DOC_NO As String
'Dim sMOF_DOC_DATE As String
'Dim sPART_TYPE As String


   AcceptData = False
   
   sService_option = "Y"
   sF128_ID = Trim$(mF1281_701.F128_ID)
   sF020_ID = Trim$(mF1281_701.F020_ID)
   sORG_ID = Trim$(gUser.Org_ID)
   sCONSIGNEE_NAME = Trim$(cboCONSIGNEE_NAME.Text)
   sCONSIGNEE_POS = Trim$(txtCONSIGNEE_POS.Text)
   sCONSIGNEE_DATE = DateDMY2YMD(Trim$(mskCONSIGNEE_DATE_P1))
   sREMARK = Trim$(txtREMARK.Text)
   sBUDGET_TYPE = Trim$(gCurrBudgetEquipType)
   sUSER_NAME = Trim$(gUser.UserName)
'DELETE 6/1/2011
'   If chkFineFlag.value Then
'      sFINE_FLAG = "Y"
'   Else
'      sFINE_FLAG = "N"
'   End If
'   sFINE_AMOUNT = Format_Number(txtFINE_AMOUNT.Text, 2, False)
'   sFINE_REMARK = txtFINE_REMARK.Text
   
'   '28/07/04
'   sPART_TYPE = Trim$(txtPART_TYPE.Text)
'   sMOF_DOC_NO = Trim$(txtMOF_DOC_NO.Text)
'   If Trim$(mskMOF_DOC_DATE.Text) <> gConstMskDate Then
'      sMOF_DOC_DATE = DateDMY2YMD(Trim$(mskMOF_DOC_DATE.Text))
'   Else
'      sMOF_DOC_DATE = ""
'   End If
'   '28/07/04

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "F128_ID", sF128_ID) Then GoTo BEFORE_EXIT
   If sF020_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F020_ID", sF020_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONSIGNEE_NAME", sCONSIGNEE_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONSIGNEE_POS", sCONSIGNEE_POS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONSIGNEE_DATE", sCONSIGNEE_DATE) Then GoTo BEFORE_EXIT
   If sREMARK <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FINE_FLAG", sFINE_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FINE_AMOUNT", sFINE_AMOUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FINE_REMARK", sFINE_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME ", sUSER_NAME) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E7_UpdF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgThai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If val(sData) = RET_INVALID_PRECONDITION Then
      'Call GetResMsg(0, GetMsg(edit_Data_Fail, pMsgThai), pMsg, vbCritical, MSG_TITLE_CRITICAL)
      Call GetResMsg(0, "ไม่สามารถตรวจรับได้เนื่องจาก" & pMsgThai, pMsg, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf Not SASDShow_Return_Insert(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtUPDATE_USER.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUPDATE_DATETIME.Text = ThaiDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   '31/03/2548
   mF1281_701.JOURNAL_DATETIME = gSASc.SASDGetValue(rcode, "JOURNAL_DATETIME")
   If mF1281_701.JOURNAL_DATETIME <> "" Then
      mskCurrent_Date.Text = ThaiDate(mF1281_701.JOURNAL_DATETIME)
   Else
      mskCurrent_Date.Text = ""
   End If
   '31/03/2548

   AcceptData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AcceptData")
   Err.Raise gErrhandler.LastErrNo, "AcceptData", gErrhandler.LastErrMsg
End Function

'#################################### ExceptData ##########################################'
Private Function ExceptData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim pCode As String
Dim pMsg As String
Dim pMsgDetail As String
Dim i As Long
Dim j As Long
Dim lRows As Long

Dim sF128_ID As String
Dim sF020_ID As String
Dim sORG_ID As String
Dim sCONSIGNEE_NAME As String
Dim sCONSIGNEE_POS As String
Dim sCONSIGNEE_DATE As String
Dim sREMARK As String
Dim sBUDGET_TYPE As String
Dim sUSER_NAME As String
Dim sService_option As String

Dim sMOF_DOC_NO As String
Dim sMOF_DOC_DATE As String
Dim sPART_TYPE As String

   ExceptData = False
   
   sF128_ID = Trim$(mF1281_701.F128_ID)
   sF020_ID = Trim$(mF1281_701.F020_ID)
   sORG_ID = Trim$(gUser.Org_ID)
   sCONSIGNEE_NAME = Trim$(cboCONSIGNEE_NAME.Text)
   sCONSIGNEE_POS = Trim$(txtCONSIGNEE_POS.Text)
   sCONSIGNEE_DATE = DateDMY2YMD(Trim$(mskCONSIGNEE_DATE_P1))
   sREMARK = Trim$(txtREMARK.Text)
   sBUDGET_TYPE = Trim$(gCurrBudgetEquipType)
   sUSER_NAME = Trim$(gUser.UserName)
   sService_option = "N"
   
'   '28/07/04
'   sPART_TYPE = Trim$(txtPART_TYPE.Text)
'   sMOF_DOC_NO = Trim$(txtMOF_DOC_NO.Text)
'   If Trim$(mskMOF_DOC_DATE.Text) <> gConstMskDate Then
'      sMOF_DOC_DATE = DateDMY2YMD(Trim$(mskMOF_DOC_DATE.Text))
'   Else
'      sMOF_DOC_DATE = ""
'   End If
'   '28/07/04

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSASc, pSASD, "F128_ID", sF128_ID) Then GoTo BEFORE_EXIT
   
   If sF020_ID <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "F020_ID", sF020_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   If sREMARK <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGNEE_NAME", sCONSIGNEE_NAME) Then GoTo BEFORE_EXIT
   End If
   
   If sREMARK <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGNEE_POS", sCONSIGNEE_POS) Then GoTo BEFORE_EXIT
   End If
   
   If sREMARK <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CONSIGNEE_DATE", sCONSIGNEE_DATE) Then GoTo BEFORE_EXIT
   End If
   
   If sREMARK <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME ", sUSER_NAME) Then GoTo BEFORE_EXIT
   
'   '28/07/04
'   If sPART_TYPE <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE", sPART_TYPE) Then GoTo BEFORE_EXIT
'   End If
'   If sMOF_DOC_NO <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "MOF_DOC_NO", sMOF_DOC_NO) Then GoTo BEFORE_EXIT
'   End If
'   If sMOF_DOC_DATE <> "" Then
'      If Not SASDAddVar(gSASc, pSASD, "MOF_DOC_DATE", sMOF_DOC_DATE) Then GoTo BEFORE_EXIT
'   End If
'   '28/07/04

   'CALL SERVICE E7_UpdF128_1
'   rcode = gSASc.CallService("E7_UpdF128_1", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E7_UpdF128_1" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E7_UpdF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   
   pCode = gSASc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSASc.SASDGetValue(rcode, "RET_MSG")
   pMsgDetail = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   
   If pCode <> 0 Then
      Select Case val(pCode)
         Case RET_INVALID_NOT_NULL To RET_INVALID_FORMAT ' 1001-1002
            gDetail = pMsg
            Call MsgBox(GetMsg(Invalid_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_DUPLICATE_DATA '1003
            gDetail = pMsg
            MsgBox GetMsg(Duplicate_Data, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL
            GoTo BEFORE_EXIT
         Case RET_INVALID_PRECONDITION ' 1005
            gDetail = pMsg
            MsgBox "ไม่สามารถยกเลิกการตรวจรับได้ เนื่องจาก " & pMsgDetail, vbCritical, MSG_TITLE_CRITICAL
            GoTo BEFORE_EXIT
         Case RET_DATA_NOT_FOUND ' 1004
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case RET_INVALID_DATABASE ' 1006
            gDetail = pMsg
            Call MsgBox(GetMsg(Delete_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
         Case Else
            gDetail = pMsg
            Call MsgBox(GetMsg(edit_Data_Fail, pMsgDetail), vbCritical, MSG_TITLE_CRITICAL)
            GoTo BEFORE_EXIT
      End Select
      
   End If
   
   'If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT

   txtUPDATE_USER.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUPDATE_DATETIME.Text = ThaiDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   
   '31/03/2548
   mF1281_701.JOURNAL_DATETIME = gSASc.SASDGetValue(rcode, "JOURNAL_DATETIME")
   If mF1281_701.JOURNAL_DATETIME <> "" Then
      mskCurrent_Date.Text = ThaiDate(mF1281_701.JOURNAL_DATETIME)
   Else
      mskCurrent_Date.Text = ""
   End If
   '31/03/2548
   
   
   ExceptData = True
   
  
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExceptData")
   Err.Raise gErrhandler.LastErrNo, "ExceptData", gErrhandler.LastErrMsg
End Function


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sCompare As Long
   ValidateData = False
   
   If Trim$(txtF1281_NO.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, Label1.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF1281_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   
   If ScreenMode = "Accept" Then
   
      If Trim$(cboCONSIGNEE_NAME.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, Label16.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         cboCONSIGNEE_NAME.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Trim$(txtCONSIGNEE_POS.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, Label15.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtCONSIGNEE_POS.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      'sCompare = DateCompare(Trim$(mskCONSIGNEE_DATE_P1.Text), Trim$(mskEXPIRE_DATE_P2.Text))
      'If sCompare < 0 Then
      '   Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่ตรวจรับมากกว่าวันที่สิ้นสุดการส่งมอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      '   mLock.UnlockUI
      '   If mskCONSIGNEE_DATE_P1.Enabled Then
      '      mskCONSIGNEE_DATE_P1.SetFocus
      '   End If
      '   GoTo BEFORE_EXIT
      'End If
      
      If Trim$(mskCONSIGNEE_DATE_P1.Text) = "" Then
         Call MsgBox(GetMsg(Missing_Data, Label17.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskCONSIGNEE_DATE_P1.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not Validate_Date_MaskEd(mskCONSIGNEE_DATE_P1, Label17.Caption, True) Then
            mLock.UnlockUI
            mskCONSIGNEE_DATE_P1.Enabled = True
            mskCONSIGNEE_DATE_P1.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
      sCompare = DateCompare(Trim$(mskF1281_DATE_P3.Text), Trim$(mskCONSIGNEE_DATE_P1.Text))
      If sCompare < 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่ตรวจรับน้อยกว่าวันที่จัดทำเอกสาร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskCONSIGNEE_DATE_P1.Enabled Then
            mskCONSIGNEE_DATE_P1.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
    
'DELETE 6/1/2011
'      If fraFine.Visible Then
'         If chkFineFlag.value = vbChecked Then
'            If Trim$(txtFINE_AMOUNT.Text) = "" Then
'               Call MsgBox(GetMsg(Missing_Data, Label50.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'               mLock.UnlockUI
'               txtFINE_AMOUNT.SetFocus
'               GoTo BEFORE_EXIT
'            End If
'         End If
'      End If
   
   End If
   
'   If Trim$(mskEXPIRE_DATE_P2.Text) = "" Then
'      Call MsgBox(GetMsg(Missing_Data, Label7.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      mskEXPIRE_DATE_P2.SetFocus
'      GoTo BEFORE_EXIT
'   Else
'      If Not Validate_Date_MaskEd(mskEXPIRE_DATE_P2, Label7.Caption, True) Then
'         mLock.UnlockUI
'         mskEXPIRE_DATE_P2.Enabled = True
'         mskEXPIRE_DATE_P2.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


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

Private Sub cmdFineDetail_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   Set mFrmEMSS748 = New frmEMSS748
   Load mFrmEMSS748
   If Not mFrmEMSS748.Init(mF1281_701.F128_ID, mF1281_701.Org_ID, mF1281_701.BUDGET_TYPE _
                                             , mF1281_701.SUPPLIER_ID, mF1281_701.F140_ID, mF1281_701.F143_ID _
                                             , mF1281_701.F128_NO, mF1281_701.F1281_DATE_P3, mF1281_701.F101_NO, mF1281_701.F101_DATE _
                                             , mF1281_701.F128_NO, mF1281_701.F128_DATE, mF1281_701.EXPIRE_DATE_P2 _
                                             , mF1281_701.SUPPLIER_NAME, mF1281_701.FINE_REMARK _
                                             , mF1281_701.MOF_DOC_DATE) Then
      GoTo ErrHandle2
   End If
   
   Call Openform_Child(mFrmEMSS748, frmMain.hWnd, True)
   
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
   Resume ErrHandle2
ErrHandle2:
   On Error Resume Next
   If Not mFrmEMSS748 Is Nothing Then
      Unload mFrmEMSS748
      Set mFrmEMSS748 = Nothing
   End If
   GoTo BEFORE_EXIT
End Sub

Private Sub mFrmEMSS748_Update(pFINE_FLAG As String, pFINE_AMOUNT As String, pFINE_REMARK As String, pF140_ID As String, pF140_NO As String, pF140_DATE As String, pF143_ID As String, pF143_NO As String, pF143_DATE As String)
On Error GoTo ErrHandle
   
   mF1281_701.FINE_FLAG = pFINE_FLAG
   mF1281_701.FINE_AMOUNT = pFINE_AMOUNT
   mF1281_701.FINE_REMARK = pFINE_REMARK
   mF1281_701.F140_ID = pF140_ID
   mF1281_701.F140_NO = pF140_NO
   mF1281_701.F140_DATE = pF140_DATE
   mF1281_701.F143_ID = pF143_ID
   mF1281_701.F143_NO = pF143_NO
   mF1281_701.F143_DATE = pF143_DATE
   
   If mF1281_701.FINE_FLAG = "Y" Then
      chkFINE_FLAG.Enabled = False
   Else
      chkFINE_FLAG.value = vbUnchecked
      chkFINE_FLAG.Enabled = True And mF1281_701.MOF_DOC_DATE = ""
   End If
   If ChangeFormatDate(mF1281_701.F140_DATE) <> "" Then
      mskF140_DATE.Text = ThaiDate(ChangeFormatDate(mF1281_701.F140_DATE))
   Else
      mskF140_DATE.Text = ChangeFormatDate(mF1281_701.F140_DATE)
   End If
   If ChangeFormatDate(mF1281_701.F143_DATE) <> "" Then
      mskF143_DATE.Text = ThaiDate(ChangeFormatDate(mF1281_701.F143_DATE))
   Else
      mskF143_DATE.Text = ChangeFormatDate(mF1281_701.F143_DATE)
   End If
   txtFINE_AMOUNT.Text = ""
   If CDbl_EX(mF1281_701.FINE_AMOUNT) > 0 Then
      txtFINE_AMOUNT.Text = Format_Number(Trim$(mF1281_701.FINE_AMOUNT), 2, True)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Sub chkFINE_FLAG_Click()
On Error GoTo ErrHandle
   If chkFINE_FLAG.value = vbChecked Then
      cmdFineDetail.Enabled = cBoolTag(cmdFineDetail.tag)
   Else
      cmdFineDetail.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Sub

Private Function UpdateF101AccStatus() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   Dim strServiceOption As String
   Dim strF128ID As String
   Dim strOrgID As String
   Dim strBudgetType As String
   Dim strReqStatus As String

   UpdateF101AccStatus = False
   
   strServiceName = "E6_UpdF101AccStatus"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   strServiceOption = mServiceOption
   strF128ID = mF1281_701.F128_ID
   strOrgID = gUser.Org_ID
   strBudgetType = gCurrBudgetType
   strReqStatus = REQ_STATUS_REQUEST_SPEND
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "F128_ID", strF128ID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", strBudgetType) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "REQ_STATUS", strReqStatus) Then
      GoTo BEFORE_EXIT:
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateF101AccStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateF101AccStatus")
   Err.Raise gErrhandler.LastErrNo, "UpdateF101AccStatus", gErrhandler.LastErrMsg
End Function

