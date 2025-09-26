VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS714 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7305
   ClientLeft      =   540
   ClientTop       =   1425
   ClientWidth     =   11880
   LinkTopic       =   "Form3"
   ScaleHeight     =   7305
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7035
      Left            =   60
      TabIndex        =   36
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   420
         Left            =   6090
         TabIndex        =   126
         Top             =   6435
         Width           =   1605
      End
      Begin VB.Frame franame 
         BackColor       =   &H00FFFFFF&
         Height          =   795
         Left            =   6060
         TabIndex        =   129
         Top             =   120
         Width           =   5475
         Begin VB.Label lblReport 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00BB5500&
            Height          =   555
            Left            =   45
            TabIndex        =   130
            Top             =   120
            Width           =   5340
         End
      End
      Begin VB.Frame fraFile 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   645
         Left            =   0
         TabIndex        =   125
         Top             =   6300
         Width           =   6015
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   5370
            TabIndex        =   75
            TabStop         =   0   'False
            Top             =   150
            Width           =   375
         End
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Enabled         =   0   'False
            Height          =   285
            Left            =   135
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   225
            Width           =   1095
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1245
            TabIndex        =   73
            Top             =   180
            Width           =   4065
            _ExtentX        =   7170
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   420
         Left            =   9930
         TabIndex        =   128
         Top             =   6435
         Width           =   1605
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5400
         Left            =   6060
         TabIndex        =   37
         Top             =   900
         Width           =   5475
         Begin VB.Frame Frame9 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Caption         =   "825,827-829"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2385
            Left            =   600
            TabIndex        =   93
            Top             =   2880
            Width           =   4875
            Begin VB.CheckBox Check1 
               BackColor       =   &H00C0FFFF&
               Caption         =   "แสดงข้อมูลศูนย์เครื่องจักรกล"
               Height          =   255
               Left            =   1690
               TabIndex        =   152
               Top             =   1720
               Width           =   2400
            End
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Index           =   3
               Left            =   2370
               TabIndex        =   123
               TabStop         =   0   'False
               Top             =   1365
               Width           =   375
            End
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Index           =   2
               Left            =   2370
               TabIndex        =   120
               TabStop         =   0   'False
               Top             =   975
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               HelpContextID   =   1
               Index           =   2
               Left            =   2760
               TabIndex        =   121
               Top             =   975
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   3
               Left            =   2760
               TabIndex        =   124
               Top             =   1365
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Index           =   2
               Left            =   1695
               TabIndex        =   119
               Top             =   975
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskOrg 
               Height          =   315
               Index           =   3
               Left            =   1695
               TabIndex        =   122
               Top             =   1365
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   0
               Left            =   1695
               TabIndex        =   118
               Top             =   570
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   600
               TabIndex        =   92
               Top             =   600
               Width           =   1035
            End
            Begin VB.Label Label30 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "กระดาษ A4"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3600
               TabIndex        =   96
               Top             =   4800
               Width           =   1200
            End
            Begin VB.Label Label29 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "ถึง"
               Height          =   195
               Left            =   1455
               TabIndex        =   95
               Top             =   1410
               Width           =   180
            End
            Begin VB.Label Label27 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "ศูนย์เครื่องจักรกล จาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   60
               TabIndex        =   94
               Top             =   1050
               Width           =   1575
            End
         End
         Begin VB.Frame Frame7 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   795
            Left            =   1200
            TabIndex        =   45
            Top             =   4620
            Width           =   705
            Begin VB.CommandButton cmdOrgId 
               Caption         =   "..."
               Height          =   300
               Index           =   7
               Left            =   2130
               TabIndex        =   17
               TabStop         =   0   'False
               Top             =   630
               Width           =   315
            End
            Begin VB.CommandButton cmdPType 
               Caption         =   "..."
               Height          =   300
               Index           =   7
               Left            =   2130
               TabIndex        =   29
               TabStop         =   0   'False
               Top             =   1050
               Width           =   315
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   7
               Left            =   2490
               TabIndex        =   66
               TabStop         =   0   'False
               Top             =   630
               Width           =   2535
               _ExtentX        =   4471
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtPTypeCode 
               Height          =   315
               Index           =   7
               Left            =   1350
               TabIndex        =   26
               Top             =   1050
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin MSMask.MaskEdBox mskOrgCode 
               Height          =   300
               Index           =   7
               Left            =   1350
               TabIndex        =   12
               Top             =   630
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
               Index           =   7
               Left            =   1350
               TabIndex        =   5
               Top             =   210
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtPTypeName 
               Height          =   315
               Index           =   7
               Left            =   2490
               TabIndex        =   67
               TabStop         =   0   'False
               Top             =   1050
               Width           =   2535
               _ExtentX        =   4471
               _ExtentY        =   556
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
            Begin VB.Label Label24 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   420
               TabIndex        =   71
               Top             =   240
               Width           =   945
            End
            Begin VB.Label lblorgCode7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   45
               TabIndex        =   56
               Top             =   630
               Width           =   1260
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทพัสดุ"
               Height          =   255
               Left            =   150
               TabIndex        =   55
               Top             =   1050
               Width           =   1155
            End
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   405
            Left            =   4920
            TabIndex        =   42
            Top             =   960
            Width           =   405
            Begin EMS.SmartTextBox txtBrandcode 
               Height          =   315
               Index           =   4
               Left            =   1350
               TabIndex        =   19
               Top             =   1365
               Width           =   735
               _ExtentX        =   1296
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
            Begin EMS.SmartTextBox txtBrandName 
               Height          =   315
               Index           =   4
               Left            =   2490
               TabIndex        =   79
               TabStop         =   0   'False
               Top             =   1350
               Width           =   2565
               _ExtentX        =   4524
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
            Begin VB.CommandButton cmdBrandCode 
               Caption         =   "..."
               Height          =   285
               Index           =   4
               Left            =   2130
               TabIndex        =   78
               Top             =   1365
               Width           =   315
            End
            Begin VB.ComboBox cboLot 
               Height          =   315
               Index           =   4
               ItemData        =   "frmEMSS714.frx":0000
               Left            =   3450
               List            =   "frmEMSS714.frx":0002
               Style           =   2  'Dropdown List
               TabIndex        =   6
               Top             =   180
               Width           =   585
            End
            Begin VB.CommandButton cmdPartCode 
               Caption         =   "..."
               Height          =   300
               Index           =   4
               Left            =   2490
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   1740
               Width           =   315
            End
            Begin VB.CommandButton cmdOrgId 
               Caption         =   "..."
               Height          =   300
               Index           =   4
               Left            =   2130
               TabIndex        =   13
               TabStop         =   0   'False
               Top             =   600
               Width           =   315
            End
            Begin VB.CommandButton cmdPType 
               Caption         =   "..."
               Height          =   300
               Index           =   4
               Left            =   2130
               TabIndex        =   20
               TabStop         =   0   'False
               Top             =   990
               Width           =   315
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   4
               Left            =   2520
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   600
               Width           =   2535
               _ExtentX        =   4471
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtPTypeCode 
               Height          =   315
               Index           =   4
               Left            =   1350
               TabIndex        =   18
               Top             =   990
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtPartCode 
               Height          =   315
               Index           =   4
               Left            =   1350
               TabIndex        =   21
               Top             =   1740
               Width           =   1095
               _ExtentX        =   1931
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
            Begin EMS.SmartTextBox txtPartName 
               Height          =   315
               Index           =   4
               Left            =   2850
               TabIndex        =   61
               TabStop         =   0   'False
               Top             =   1740
               Width           =   2205
               _ExtentX        =   3889
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   4
               Left            =   1350
               TabIndex        =   2
               Top             =   180
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin MSMask.MaskEdBox mskOrgCode 
               Height          =   300
               Index           =   4
               Left            =   1350
               TabIndex        =   9
               Top             =   600
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtPTypeName 
               Height          =   315
               Index           =   4
               Left            =   2490
               TabIndex        =   60
               TabStop         =   0   'False
               Top             =   975
               Width           =   2565
               _ExtentX        =   4524
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
               Locked          =   -1  'True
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
            Begin VB.Label lblBrand 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสยี่ห้อพัสดุ"
               Height          =   255
               Left            =   270
               TabIndex        =   77
               Top             =   1395
               Width           =   1035
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประจำงวด"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2610
               TabIndex        =   72
               Top             =   210
               Width           =   735
            End
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   270
               TabIndex        =   68
               Top             =   225
               Width           =   1035
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเลขพัสดุ"
               Height          =   255
               Left            =   270
               TabIndex        =   52
               Top             =   1770
               Width           =   1035
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   45
               TabIndex        =   46
               Top             =   645
               Width           =   1260
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทพัสดุ"
               Height          =   255
               Left            =   90
               TabIndex        =   41
               Top             =   1035
               Width           =   1215
            End
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   705
            Left            =   4650
            TabIndex        =   40
            Top             =   4560
            Width           =   825
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   3
               Left            =   1350
               TabIndex        =   1
               Top             =   600
               Width           =   765
               _ExtentX        =   1349
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin VB.CommandButton cmdPType 
               Caption         =   "..."
               Height          =   300
               Index           =   3
               Left            =   2130
               TabIndex        =   23
               TabStop         =   0   'False
               Top             =   1440
               Width           =   315
            End
            Begin VB.CommandButton cmdOrgId 
               Caption         =   "..."
               Height          =   300
               Index           =   3
               Left            =   2130
               TabIndex        =   14
               TabStop         =   0   'False
               Top             =   990
               Width           =   315
            End
            Begin VB.ComboBox cboMonth 
               Height          =   315
               Index           =   3
               ItemData        =   "frmEMSS714.frx":0004
               Left            =   1350
               List            =   "frmEMSS714.frx":000B
               Style           =   2  'Dropdown List
               TabIndex        =   0
               Top             =   180
               Width           =   1395
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   3
               Left            =   2490
               TabIndex        =   57
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2445
               _ExtentX        =   4313
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtPTypeCode 
               Height          =   315
               Index           =   3
               Left            =   1350
               TabIndex        =   22
               Top             =   1440
               Width           =   735
               _ExtentX        =   1296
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
            Begin EMS.SmartTextBox txtPTypeName 
               Height          =   315
               Index           =   3
               Left            =   2490
               TabIndex        =   58
               TabStop         =   0   'False
               Top             =   1440
               Width           =   2445
               _ExtentX        =   4313
               _ExtentY        =   556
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
            Begin MSMask.MaskEdBox mskOrgCode 
               Height          =   300
               Index           =   3
               Left            =   1350
               TabIndex        =   8
               Top             =   1020
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label23 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   330
               TabIndex        =   70
               Top             =   630
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทพัสดุ"
               Height          =   255
               Left            =   150
               TabIndex        =   69
               Top             =   1470
               Width           =   1155
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   45
               TabIndex        =   39
               Top             =   1050
               Width           =   1260
            End
            Begin VB.Label Label1 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   930
               TabIndex        =   38
               Top             =   210
               Width           =   435
            End
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   1725
            Left            =   2760
            TabIndex        =   44
            Top             =   3540
            Width           =   1125
            Begin VB.ComboBox cboLot 
               Height          =   315
               Index           =   6
               ItemData        =   "frmEMSS714.frx":0012
               Left            =   3300
               List            =   "frmEMSS714.frx":0014
               Style           =   2  'Dropdown List
               TabIndex        =   7
               Top             =   180
               Width           =   585
            End
            Begin VB.CommandButton cmdOrgId 
               Caption         =   "..."
               Height          =   300
               Index           =   6
               Left            =   2160
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   600
               Width           =   315
            End
            Begin VB.CommandButton cmdPType 
               Caption         =   "..."
               Height          =   300
               Index           =   6
               Left            =   2160
               TabIndex        =   28
               TabStop         =   0   'False
               Top             =   1020
               Width           =   315
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   6
               Left            =   2520
               TabIndex        =   64
               TabStop         =   0   'False
               Top             =   600
               Width           =   2535
               _ExtentX        =   4471
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtPTypeCode 
               Height          =   315
               Index           =   6
               Left            =   1380
               TabIndex        =   25
               Top             =   1020
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtPTypeName 
               Height          =   315
               Index           =   6
               Left            =   2520
               TabIndex        =   65
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2535
               _ExtentX        =   4471
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   6
               Left            =   1380
               TabIndex        =   4
               Top             =   180
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin MSMask.MaskEdBox mskOrgCode 
               Height          =   300
               Index           =   6
               Left            =   1380
               TabIndex        =   11
               Top             =   600
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   300
               TabIndex        =   53
               Top             =   210
               Width           =   1035
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประจำงวด"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2460
               TabIndex        =   51
               Top             =   210
               Width           =   735
            End
            Begin VB.Label lblOrgCode 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   75
               TabIndex        =   50
               Top             =   600
               Width           =   1260
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทพัสดุ"
               Height          =   255
               Left            =   120
               TabIndex        =   49
               Top             =   1020
               Width           =   1215
            End
         End
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   1215
            Left            =   1470
            TabIndex        =   43
            Top             =   3750
            Width           =   1035
            Begin VB.CommandButton cmdPType 
               Caption         =   "..."
               Height          =   300
               Index           =   5
               Left            =   2160
               TabIndex        =   27
               TabStop         =   0   'False
               Top             =   1020
               Width           =   315
            End
            Begin VB.CommandButton cmdOrgId 
               Caption         =   "..."
               Height          =   300
               Index           =   5
               Left            =   2160
               TabIndex        =   15
               TabStop         =   0   'False
               Top             =   600
               Width           =   315
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   5
               Left            =   2520
               TabIndex        =   62
               TabStop         =   0   'False
               Top             =   600
               Width           =   2595
               _ExtentX        =   4577
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtPTypeCode 
               Height          =   315
               Index           =   5
               Left            =   1380
               TabIndex        =   24
               Top             =   1020
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtPTypeName 
               Height          =   315
               Index           =   5
               Left            =   2520
               TabIndex        =   63
               TabStop         =   0   'False
               Top             =   1020
               Width           =   2595
               _ExtentX        =   4577
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   5
               Left            =   1380
               TabIndex        =   3
               Top             =   180
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin MSMask.MaskEdBox mskOrgCode 
               Height          =   300
               Index           =   5
               Left            =   1380
               TabIndex        =   10
               Top             =   600
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   300
               TabIndex        =   54
               Top             =   210
               Width           =   1035
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทพัสดุ"
               Height          =   255
               Left            =   120
               TabIndex        =   48
               Top             =   1020
               Width           =   1215
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสหน่วยงาน"
               Height          =   255
               Left            =   240
               TabIndex        =   47
               Top             =   600
               Width           =   1095
            End
         End
         Begin VB.Frame Frame8 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Caption         =   "825,827-829"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   675
            Left            =   4770
            TabIndex        =   80
            Top             =   180
            Width           =   675
            Begin VB.ComboBox cboStatus 
               Height          =   315
               Left            =   1710
               Style           =   2  'Dropdown List
               TabIndex        =   117
               Top             =   3330
               Width           =   1515
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   2
               Left            =   2895
               Picture         =   "frmEMSS714.frx":0016
               Style           =   1  'Graphical
               TabIndex        =   114
               TabStop         =   0   'False
               Top             =   2580
               Width           =   315
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   0
               Left            =   2880
               Picture         =   "frmEMSS714.frx":0716
               Style           =   1  'Graphical
               TabIndex        =   110
               TabStop         =   0   'False
               Top             =   1845
               Width           =   315
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   1
               Left            =   2880
               Picture         =   "frmEMSS714.frx":0E16
               Style           =   1  'Graphical
               TabIndex        =   112
               TabStop         =   0   'False
               Top             =   2205
               Width           =   315
            End
            Begin VB.CommandButton cmdEq 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   2370
               TabIndex        =   107
               TabStop         =   0   'False
               Top             =   1425
               Width           =   375
            End
            Begin VB.CommandButton cmdEq 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   2370
               TabIndex        =   104
               TabStop         =   0   'False
               Top             =   1020
               Width           =   375
            End
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   2370
               TabIndex        =   98
               TabStop         =   0   'False
               Top             =   225
               Width           =   375
            End
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   2370
               TabIndex        =   101
               TabStop         =   0   'False
               Top             =   615
               Width           =   375
            End
            Begin EMS.SmartTextBox txtEqDesc 
               Height          =   315
               Index           =   1
               Left            =   2760
               TabIndex        =   108
               Top             =   1425
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtEqDesc 
               Height          =   315
               Index           =   0
               Left            =   2760
               TabIndex        =   105
               Top             =   1020
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               HelpContextID   =   1
               Index           =   0
               Left            =   2760
               TabIndex        =   99
               Top             =   225
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtOrgDesc 
               Height          =   315
               Index           =   1
               Left            =   2760
               TabIndex        =   102
               Top             =   615
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtEq 
               Height          =   315
               Index           =   1
               Left            =   1695
               TabIndex        =   106
               Top             =   1425
               Width           =   675
               _ExtentX        =   1191
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox txtEq 
               Height          =   315
               Index           =   0
               Left            =   1695
               TabIndex        =   103
               Top             =   1020
               Width           =   645
               _ExtentX        =   1138
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               MaxLength       =   2
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Index           =   0
               Left            =   1695
               TabIndex        =   97
               Top             =   225
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskOrg 
               Height          =   315
               Index           =   1
               Left            =   1695
               TabIndex        =   100
               Top             =   615
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   285
               Index           =   0
               Left            =   1695
               TabIndex        =   109
               Top             =   1845
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   285
               Index           =   1
               Left            =   1695
               TabIndex        =   111
               Top             =   2205
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   285
               Index           =   2
               Left            =   1710
               TabIndex        =   113
               Top             =   2580
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   285
               Index           =   3
               Left            =   1710
               TabIndex        =   115
               Top             =   2940
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   3
               Left            =   2895
               Picture         =   "frmEMSS714.frx":1516
               Style           =   1  'Graphical
               TabIndex        =   116
               TabStop         =   0   'False
               Top             =   2940
               Width           =   315
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "สถานะ"
               Height          =   195
               Left            =   1170
               TabIndex        =   90
               Top             =   3375
               Width           =   465
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "ถึง"
               Height          =   195
               Left            =   1455
               TabIndex        =   89
               Top             =   2970
               Width           =   180
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "วันที่จ่าย จาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   735
               TabIndex        =   88
               Top             =   2550
               Width           =   900
            End
            Begin VB.Label Label44 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "ถึง"
               Height          =   195
               Left            =   1455
               TabIndex        =   87
               Top             =   2235
               Width           =   180
            End
            Begin VB.Label Label45 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "วันทำเอกสาร จาก"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   405
               TabIndex        =   86
               Top             =   1815
               Width           =   1230
            End
            Begin VB.Label Label79 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0E0FF&
               Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
               ForeColor       =   &H00000000&
               Height          =   525
               Left            =   330
               TabIndex        =   85
               Top             =   960
               Width           =   1290
            End
            Begin VB.Label Label81 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "ศูนย์เครื่องจักรกล จาก"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   60
               TabIndex        =   84
               Top             =   300
               Width           =   1575
            End
            Begin VB.Label Label83 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "ถึง"
               Height          =   195
               Left            =   1455
               TabIndex        =   83
               Top             =   1470
               Width           =   180
            End
            Begin VB.Label Label84 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0E0FF&
               Caption         =   "ถึง"
               Height          =   195
               Left            =   1455
               TabIndex        =   82
               Top             =   660
               Width           =   180
            End
            Begin VB.Label Label85 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "กระดาษ A4"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   3600
               TabIndex        =   81
               Top             =   4800
               Width           =   1200
            End
         End
         Begin VB.Frame Frame10 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   3585
            Left            =   240
            TabIndex        =   131
            Top             =   420
            Width           =   5055
            Begin VB.CommandButton cmdPType 
               Caption         =   "..."
               Height          =   300
               Index           =   1
               Left            =   2130
               TabIndex        =   148
               TabStop         =   0   'False
               Top             =   1770
               Width           =   315
            End
            Begin VB.CommandButton cmdOrgId 
               Caption         =   "..."
               Height          =   300
               Index           =   1
               Left            =   2130
               TabIndex        =   144
               TabStop         =   0   'False
               Top             =   990
               Width           =   315
            End
            Begin VB.CommandButton cmdPType 
               Caption         =   "..."
               Height          =   300
               Index           =   0
               Left            =   2130
               TabIndex        =   134
               TabStop         =   0   'False
               Top             =   1380
               Width           =   315
            End
            Begin VB.CommandButton cmdOrgId 
               Caption         =   "..."
               Height          =   300
               Index           =   0
               Left            =   2130
               TabIndex        =   133
               TabStop         =   0   'False
               Top             =   600
               Width           =   315
            End
            Begin VB.ComboBox cboLot 
               Height          =   315
               Index           =   0
               ItemData        =   "frmEMSS714.frx":1C16
               Left            =   3300
               List            =   "frmEMSS714.frx":1C18
               Style           =   2  'Dropdown List
               TabIndex        =   132
               Top             =   180
               Width           =   585
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   0
               Left            =   2490
               TabIndex        =   135
               TabStop         =   0   'False
               Top             =   600
               Width           =   2565
               _ExtentX        =   4524
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtPTypeCode 
               Height          =   315
               Index           =   0
               Left            =   1380
               TabIndex        =   136
               Top             =   1380
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtPTypeName 
               Height          =   315
               Index           =   0
               Left            =   2490
               TabIndex        =   137
               TabStop         =   0   'False
               Top             =   1380
               Width           =   2565
               _ExtentX        =   4524
               _ExtentY        =   556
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
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   1
               Left            =   1380
               TabIndex        =   138
               Top             =   180
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin MSMask.MaskEdBox mskOrgCode 
               Height          =   300
               Index           =   0
               Left            =   1380
               TabIndex        =   139
               Top             =   600
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   1
               Left            =   2475
               TabIndex        =   145
               TabStop         =   0   'False
               Top             =   990
               Width           =   2565
               _ExtentX        =   4524
               _ExtentY        =   556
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
            Begin MSMask.MaskEdBox mskOrgCode 
               Height          =   300
               Index           =   1
               Left            =   1380
               TabIndex        =   146
               Top             =   990
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtPTypeCode 
               Height          =   315
               Index           =   1
               Left            =   1380
               TabIndex        =   149
               Top             =   1770
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtPTypeName 
               Height          =   315
               Index           =   1
               Left            =   2490
               TabIndex        =   150
               TabStop         =   0   'False
               Top             =   1770
               Width           =   2565
               _ExtentX        =   4524
               _ExtentY        =   556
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
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               Height          =   255
               Left            =   120
               TabIndex        =   151
               Top             =   1770
               Width           =   1215
            End
            Begin VB.Label lblOrgTo 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1140
               TabIndex        =   147
               Top             =   990
               Width           =   180
            End
            Begin VB.Label Label25 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รหัสประเภทพัสดุ"
               Height          =   255
               Left            =   120
               TabIndex        =   143
               Top             =   1380
               Width           =   1215
            End
            Begin VB.Label lblOrgFrom 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกล"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   75
               TabIndex        =   142
               Top             =   600
               Width           =   1260
            End
            Begin VB.Label Label20 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ประจำงวด"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2490
               TabIndex        =   141
               Top             =   210
               Width           =   735
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   270
               TabIndex        =   140
               Top             =   210
               Width           =   1035
            End
         End
         Begin VB.Frame Frame11 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   0  'None
            Height          =   795
            Left            =   1200
            TabIndex        =   153
            Top             =   4620
            Width           =   705
            Begin EMS.SmartTextBox txtBudgetYear 
               Height          =   315
               Index           =   11
               Left            =   1350
               TabIndex        =   154
               Top             =   210
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin VB.Label Label26 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   420
               TabIndex        =   155
               Top             =   240
               Width           =   945
            End
         End
      End
      Begin VB.CommandButton cmdview 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   420
         Index           =   0
         Left            =   8025
         TabIndex        =   127
         Top             =   6435
         Width           =   1605
      End
      Begin MSComctlLib.TreeView TreeReport 
         Height          =   6075
         Left            =   0
         TabIndex        =   91
         Top             =   90
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   10716
         _Version        =   393217
         HideSelection   =   0   'False
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComDlg.CommonDialog CmdDialog 
         Left            =   5520
         Top             =   6450
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Label lblRepName 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00BB5500&
         Height          =   285
         Left            =   6360
         TabIndex        =   76
         Top             =   360
         Width           =   1635
      End
   End
   Begin VB.PictureBox picstatus 
      Appearance      =   0  'Flat
      BackColor       =   &H00D37F53&
      BorderStyle     =   0  'None
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   0
      ScaleHeight     =   405
      ScaleWidth      =   12015
      TabIndex        =   31
      Top             =   8280
      Width           =   12015
      Begin VB.PictureBox txtStaUser 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   35
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtDateTime 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   34
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaScreenNo 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   33
         Top             =   0
         Width           =   1000
      End
      Begin VB.PictureBox txtStaVersion 
         BackColor       =   &H000000FF&
         Height          =   1000
         Left            =   0
         ScaleHeight     =   945
         ScaleWidth      =   945
         TabIndex        =   32
         Top             =   0
         Width           =   1000
      End
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS714"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS714"
Private Const FORM_TITLE = "รายงาน"
Private Const SCREEN_ID = "EMSS714"
Private mReport As Object
Private mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private m_strPartTypeID As Long
Private m_strPartTypeCode As String
Private m_strPartID As String
Private mSCREEN_NO As String
Private mOldBrandCode As String
Private mMake_ID As Long
Private lost_focus_partcode As String
Private lost_focus_parttype_code As String
Private lost_focus_makecode As String
Private mCurrent_Key_Report As String

Private Const cboStatusAll = "ทั้งหมด"
Private Const cboStatusPay = "จ่ายแล้ว"
Private Const cboStatusWait = "รอจ่าย"
Dim FlagSelectRpt As Boolean

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = 1 Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & mCurrent_Key_Report & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Locked = True
      txtToFile.Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBrandCode_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS722.SCREENNO = SCREEN_ID
   frmEMSS722.show vbModal

   If frmEMSS722.Choose Then
      lost_focus_makecode = ""
      txtBrandCode(index).Text = frmEMSS722.MakeCode
      txtBrandName(index).Text = frmEMSS722.MakeName
      lost_focus_makecode = Trim$(txtBrandCode(index).Text)

      Call E6_GetMake(index)
   End If

   Unload frmEMSS722

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBrandCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mskDate(index) = gConstMskDate
   Call ClickCalendar(mskDate(index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDate(index).SetFocus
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

Private Sub cmdEq_Click(index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ShowPopUpMachineType(txtEq(index), txtEqDesc(index))
   mLock.UnlockUI
   If txtEq(index).Enabled Then txtEq(index).SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachineType(txtTypeCode As SmartTextBox, txtDescType As SmartTextBox)
On Error GoTo ErrHandle

   Dim Frm As frmEMSS814 'ค้นรหัสประเภท
   Set Frm = New frmEMSS814
   Frm.gCase = gConstCaseTYPE_MACHINE
   Frm.gSCREEN_ID = "EMSS814"
   Frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
   Load Frm
   If Frm.gLoadForm Then
      Frm.show vbModal
      If Frm.gConfirm Then
         txtTypeCode.Text = Frm.gEQ_TYPE_CODE
         txtDescType.Text = Frm.gEQ_TYPE_NAME
      End If
   End If
   Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFind_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS725
   Dim sData As String

   Set Frm = New frmEMSS725
   Frm.gService_Type = "D"
   Load Frm
   Frm.show vbModal

   If Not Frm.SelectCancel Then
      sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
      mskOrg(index).Text = Format_OrgAddress(sData)
      txtOrgDesc(index).Text = Frm.gOrg_Name
      mskOrg(index).tag = Frm.gORG_ID
   End If
   mLock.UnlockUI
   mskOrg(index).SetFocus
   Unload Frm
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

Private Sub cmdPartCode_Click(index As Integer)
On Error GoTo ErrHandle
   Dim Frm As frmEMSS721
   Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set Frm = New frmEMSS721
'   Load Frm
   Frm.gMAKE_CODE = Trim$(txtBrandCode(index).Text)
   Frm.gMAKE_NAME = Trim$(txtBrandName(index).Text)
   Frm.lMAKE_CODE = Trim$(txtBrandCode(index).Text)

   If Len(mskOrgCode(index).tag) <> 0 Then
      Frm.OrgID = mskOrgCode(index).tag
   End If

   Frm.show vbModal

   If Len(Frm.gPART_CODE) > 0 Then
      lost_focus_partcode = ""
      lost_focus_makecode = ""
      lost_focus_parttype_code = ""
      m_strPartID = Frm.gPART_ID
      txtPartCode(index).Text = Frm.gPART_CODE
      txtPartName(index).Text = Frm.gPART_NAME
      txtBrandCode(index).Text = Frm.gMAKE_CODE
      txtBrandName(index).Text = Frm.gMAKE_NAME
      txtPTypeCode(index).Text = Frm.gPART_TYPE_CODE
      txtPTypeName(index).Text = Frm.gPART_TYPE_NAME
      mMake_ID = Frm.gMAKE_ID
      lost_focus_partcode = txtPartCode(index).Text
'      lost_focus_parttype_code = txtPTypeCode(Index).Text
      lost_focus_makecode = txtBrandCode(index).Text
   End If

   mLock.UnlockUI
   Unload Frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPartCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   Call SelectFile
'   DoEvents
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = TITLE_NAME

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "Text (*.txt)|*.txt"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   txtToFile.Text = cmdDialog.FileName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrg_Change(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrgDesc(index).Text = ""
   mskOrg(index).tag = ""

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

Private Sub mskOrg_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If mskOrg(index).Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskOrg(index))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrg(index).Text = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrg(index), , "ศูนย์เครื่องจักรกลจาก") Then mLock.UnlockUI: mskOrg(index).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg(index), txtOrgDesc(index), "ศูนย์เครื่องจักรกลจาก") Then mLock.UnlockUI: mskOrg(index).SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If mskOrgCode(index).Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightMaskEdBox(mskOrgCode(index))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call TreenReportClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_Click")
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
On Error GoTo ErrHandle

   Login = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Login")
   Err.Raise gErrhandler.LastErrNo, "Login", gErrhandler.LastErrMsg
End Function

Private Sub cmdOrgId_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS725
   Dim sData As String

   Set Frm = New frmEMSS725
   Frm.gService_Type = "D"
   Load Frm
   Frm.show vbModal

   If Not Frm.SelectCancel Then
      sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
      mskOrgCode(index).Text = Format_OrgAddress(sData)
      txtOrgName(index).Text = Frm.gOrg_Name
      mskOrgCode(index).tag = Frm.gORG_ID
   End If
   mLock.UnlockUI
   mskOrgCode(index).SetFocus
   Unload Frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgId_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdView_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case index
      Case 0
         If Not ValidateInput Then
            GoTo BEFORE_EXIT
         End If
         Call selectclass

         If chkToFile.value Then
            If Not ValidateFileName(Trim$(txtToFile.Text)) Then
               mLock.UnlockUI
               If txtToFile.Enabled And txtToFile.Visible Then
                  txtToFile.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            frmPreview.mSVSP.SaveFile = True
            frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
            Call frmPreview.mSVSP.OpenSaveFile
         Else
            frmPreview.mSVSP.SaveFile = False
         End If


         Load frmPreview
         Set mVSP = frmPreview.mSVSP
         Set mReport.SetVsp = mVSP
         If mReport.ShowData Then
            Call Openform_Child(frmPreview, frmMain.hWnd, True)
         End If
         Set mVSP = Nothing
         Set mReport = Nothing
      Case 1, 3, 5, 8, 10, 12
'Developer Modify
'        frmEMSS229.Show vbModal
      Case 2, 4, 6, 9, 11, 13
'Developer Modify
'         frmEMSS628.Show vbModal
      Case 7
'Developer Modify
'         frmEMSS632.Show vbModal
   End Select

BEFORE_EXIT:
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cmdPrint.value = False Then Exit Sub
   cmdPrint.value = False


   Debug.Print "cmdView_Click", TreeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

'#############  validate report  ################
   If Not ValidateInput Then
      GoTo BEFORE_EXIT
   End If

   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
'#############  Load Form Preview ################

   Call selectclass

   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
'#############  Preview report  ################

   If Not mReport.ShowData Then
      GoTo BEFORE_EXIT
   End If

   Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frmPrintDialog.show vbModal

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

Private Function ValidateSubField(ByVal l_index As Integer) As Boolean
On Error GoTo ErrHandle

   ValidateSubField = False

   If l_index = 4 Then ' 2 Or l_index = 3 Or l_index = 4 Then
      If txtBrandCode(l_index).Enabled And txtBrandCode(l_index).Visible Then
         If Trim$(txtBrandCode(l_index).Text) <> "" Then
            If Not E6_GetMake(l_index) Then
               GoTo BEFORE_EXIT
            ElseIf Trim$(txtBrandName(l_index).Text) = "" Then
               MsgBox "ไม่พบข้อมูลรหัสยี่ห้อพัสดุ", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               'txtBrandcode(l_index).Enabled
               txtBrandCode(l_index).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If

      If txtPartCode(l_index).Enabled And txtPartCode(l_index).Visible Then
         If Trim$(txtPartCode(l_index).Text) <> "" Then
            If Trim$(txtBrandName(l_index).Text) = "" Then
               MsgBox "กรุณากรอกรหัสยี่ห้อพัสดุ", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               'txtBrandcode(l_index).Enabled
               txtBrandCode(l_index).SetFocus
               GoTo BEFORE_EXIT
            End If

            If Not E6_GetPart(l_index) Then
               GoTo BEFORE_EXIT
            ElseIf Trim$(txtPartName(l_index).Text) = "" Then
               MsgBox "ไม่พบข้อมูลหมายเลขพัสดุ", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               'txtPartCode(l_index).Enabled
               txtPartCode(l_index).SetFocus
               GoTo BEFORE_EXIT
            End If

         End If
      End If
   End If

   If txtPTypeCode(l_index).Enabled And txtPTypeCode(l_index).Visible Then
      If Trim$(txtPTypeCode(l_index).Text) <> "" Then
         If Not GetPartType(l_index) Then
            GoTo BEFORE_EXIT
         ElseIf Trim$(txtPTypeName(l_index).Text) = "" Then
            MsgBox "ไม่พบข้อมูลรหัสประเภทพัสดุ", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            'txtPTypeCode(l_index).Enabled
            txtPTypeCode(l_index).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   ValidateSubField = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSubField")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateInput() As Boolean
On Error GoTo ErrHandle
   Dim pIndex As Long

   ValidateInput = False

   Select Case mCurrent_Key_Report  'treeReport.SelectedItem.Key
      Case "EMSR701"
         pIndex = 3
         If cboMonth(pIndex).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboMonth(pIndex).Enabled Then cboMonth(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If txtBudgetYear(pIndex).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(pIndex).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode(mskOrgCode(pIndex), txtOrgName(pIndex), "ศูนย์เครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR702"
         pIndex = 4
         If txtBudgetYear(pIndex).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(pIndex).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If cboLot(pIndex).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ประจำงวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboLot(pIndex).Enabled Then cboLot(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode(mskOrgCode(pIndex), txtOrgName(pIndex), "ศูนย์เครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR703"
         pIndex = 4
         If txtBudgetYear(pIndex).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(pIndex).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If cboLot(pIndex).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ประจำงวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboLot(pIndex).Enabled Then cboLot(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode(mskOrgCode(pIndex), txtOrgName(pIndex), "ศูนย์เครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR704"
         pIndex = 7
         If txtBudgetYear(pIndex).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(pIndex).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode(mskOrgCode(pIndex), txtOrgName(pIndex), "ศูนย์เครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR705"
         pIndex = 7
         If txtBudgetYear(pIndex).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(pIndex).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode(mskOrgCode(pIndex), txtOrgName(pIndex), "ศูนย์เครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR706"
         pIndex = 6

         If txtBudgetYear(pIndex).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(pIndex).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(pIndex).Enabled Then txtBudgetYear(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If cboLot(pIndex).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ประจำงวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboLot(pIndex).Enabled Then cboLot(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode(mskOrgCode(pIndex), txtOrgName(pIndex), "ศูนย์เครื่องจักรกล", True) Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR707"
         pIndex = 0
         If txtBudgetYear(1).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(1).Enabled Then txtBudgetYear(1).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(1).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(1).Enabled Then txtBudgetYear(1).SetFocus
            GoTo BEFORE_EXIT
         End If

         If cboLot(pIndex).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ประจำงวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboLot(pIndex).Enabled Then cboLot(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode_FromTo(mskOrgCode(pIndex), mskOrgCode(pIndex + 1), txtOrgName(pIndex), txtOrgName(pIndex + 1), False, True, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR708"
         pIndex = 0
         If txtBudgetYear(1).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(1).Enabled Then txtBudgetYear(1).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(1).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(1).Enabled Then txtBudgetYear(1).SetFocus
            GoTo BEFORE_EXIT
         End If

         If cboLot(pIndex).listindex = -1 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ประจำงวด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboLot(pIndex).Enabled Then cboLot(pIndex).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode_FromTo(mskOrgCode(pIndex), mskOrgCode(pIndex + 1), txtOrgName(pIndex), txtOrgName(pIndex + 1), False, True, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
            GoTo BEFORE_EXIT
         End If

      Case "EMSR709"
         If Not Global_Validate_OrgCode_FromTo(mskOrg(0), mskOrg(1), txtOrgDesc(0), txtOrgDesc(1), True, True, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
            GoTo BEFORE_EXIT
         End If

         If Trim$(txtEq(0).Text) <> "" Then
            If Not Check_Type_machine(txtEq(0), "รหัสประเภทเครื่องจักรกล จาก") Then GoTo BEFORE_EXIT
            If Not GetEQ_Type_Code(txtEq(0), txtEqDesc(0), "รหัสประเภทเครื่องจักรกล จาก") Then GoTo BEFORE_EXIT
         End If

         If Trim$(txtEq(1).Text) = "" Then
            If Trim$(txtEq(0).Text) <> "" Then
               txtEq(1).Text = txtEq(0).Text
               txtEqDesc(1).Text = txtEqDesc(0).Text
            End If
         Else
            If Not Check_Type_machine(txtEq(1), "รหัสประเภทเครื่องจักรกล ถึง") Then GoTo BEFORE_EXIT
            If Not GetEQ_Type_Code(txtEq(1), txtEqDesc(1), "รหัสประเภทเครื่องจักรกล ถึง") Then GoTo BEFORE_EXIT
         End If

         If Not CheckFromTo(txtEq(0).Text, txtEq(1).Text, "รหัสประเภทเครื่องจักรกล จาก", "รหัสประเภทเครื่องจักรกล ถึง") Then
            Me.Enabled = True
            If txtEq(0).Enabled Then
               txtEq(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If Not Validate_Date(mskDate(0).Text, False, , "วันที่เอกสาร จาก", , False) Then
            mLock.UnlockUI
            mskDate(0).SetFocus
            GoTo BEFORE_EXIT
         End If

         If mskDate(1).Text = gConstMskDate Then
            If mskDate(0).Text <> gConstMskDate Then
               mskDate(1).Text = mskDate(0).Text
            End If
         End If

         If Not Validate_Date(mskDate(1).Text, False, , "วันที่เอกสาร ถึง", , False) Then
            mLock.UnlockUI
            mskDate(1).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่เอกสาร จาก", "วันที่เอกสาร ถึง") Then
            mLock.UnlockUI
            mskDate(0).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Validate_Date(mskDate(2).Text, False, , "วันที่จ่าย จาก", , False) Then
            mLock.UnlockUI
            mskDate(2).SetFocus
            GoTo BEFORE_EXIT
         End If

         If mskDate(3).Text = gConstMskDate Then
            If mskDate(2).Text <> gConstMskDate Then
               mskDate(3).Text = mskDate(2).Text
            End If
         End If

         If Not Validate_Date(mskDate(3).Text, False, , "วันที่จ่าย ถึง", , False) Then
            mLock.UnlockUI
            mskDate(3).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not CheckDateFromTo(mskDate(2).Text, mskDate(3).Text, "วันที่จ่าย จาก", "วันที่จ่าย ถึง") Then
            mLock.UnlockUI
            mskDate(2).SetFocus
            GoTo BEFORE_EXIT
         End If

      ValidateInput = True
      GoTo BEFORE_EXIT

      Case "EMSR710"
         If Not Validate_Year(txtBudgetYear(0), True) Then
            mLock.UnlockUI
            If txtBudgetYear(0).Enabled Then txtBudgetYear(0).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not Global_Validate_OrgCode_FromTo(mskOrg(2), mskOrg(3), txtOrgDesc(2), txtOrgDesc(3), False, True, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
            GoTo BEFORE_EXIT
         End If

         ValidateInput = True
         GoTo BEFORE_EXIT

      Case "EMSR711"
         pIndex = 0
         If txtBudgetYear(11).Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(11).Enabled Then txtBudgetYear(11).SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(txtBudgetYear(11).Text) < 2000 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณเป็นปีพุทธศักราช"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtBudgetYear(11).Enabled Then txtBudgetYear(11).SetFocus
            GoTo BEFORE_EXIT
         End If

   End Select

   If mCurrent_Key_Report = "EMSR707" Or mCurrent_Key_Report = "EMSR708" Then
      If Len(txtPTypeCode(pIndex).Text) = 0 And Len(txtPTypeCode(pIndex + 1).Text) > 0 Then
         MsgBox GetMsg(Missing_Data, "รหัสประเภทพัสดุ"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtPTypeCode(pIndex).Enabled Then
            txtPTypeCode(pIndex).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      If Not ValidateSubField(pIndex) Then
         GoTo BEFORE_EXIT
      End If

      If Not ValidateSubField(pIndex + 1) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If pIndex <> 0 And pIndex <> 1 Then
         If Not ValidateSubField(pIndex) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   ValidateInput = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateInput")
   Err.Raise gErrhandler.LastErrNo, "ValidateInput", gErrhandler.LastErrMsg
End Function

Private Sub selectclass()
On Error GoTo ErrHandle
Dim pIndex As Long
   Select Case mCurrent_Key_Report  'treeReport.SelectedItem.Key
      Case "EMSR701"
         Set mReport = New clsRptEMSR701
         pIndex = 3
         mReport.C_ORG_ID = mskOrgCode(pIndex).tag
         mReport.C_BUDGET_YEAR = txtBudgetYear(pIndex).Text
         If m_strPartTypeID > 0 Then
            mReport.C_PART_TYPE_ID = m_strPartTypeID
         End If
         mReport.c_REPORT_DATE = val(txtBudgetYear(pIndex).Text) - 543 & "-" & Format$(cboMonth(pIndex).ItemData(cboMonth(pIndex).listindex), "00") & "-01"
         mReport.c_MONTH = cboMonth(pIndex).ItemData(cboMonth(pIndex).listindex)
         mReport.c_ORG_CODE = Left$(mskOrgCode(pIndex).Text, 3)
         mReport.c_ORG_NAME = txtOrgName(pIndex).Text

      Case "EMSR702"
         Set mReport = New clsRptEMSR702
         pIndex = 4
         mReport.C_ORG_ID = mskOrgCode(pIndex).tag
         mReport.C_BUDGET_YEAR = txtBudgetYear(pIndex).Text
         If m_strPartTypeID > 0 Then
            mReport.C_PART_TYPE_ID = m_strPartTypeID
         End If
         If mMake_ID > 0 Then
            mReport.C_MAKE_ID = mMake_ID
         End If
         If m_strPartID <> "" Then
            mReport.C_PART_ID = m_strPartID
         End If
         mReport.C_PAYMENT_PERIOD = cboLot(pIndex).ItemData(cboLot(pIndex).listindex)
         mReport.c_ORG_NAME = txtOrgName(pIndex).Text

      Case "EMSR703"
         Set mReport = New clsRptEMSR703
         pIndex = 4
         mReport.C_ORG_ID = mskOrgCode(pIndex).tag
         mReport.C_BUDGET_YEAR = txtBudgetYear(pIndex).Text
         If m_strPartTypeID > 0 Then
            mReport.C_PART_TYPE_ID = m_strPartTypeID
         End If
         If mMake_ID > 0 Then
            mReport.C_MAKE_ID = mMake_ID
         End If
         If m_strPartID <> "" Then
            mReport.C_PART_ID = m_strPartID
         End If
         mReport.C_PAYMENT_PERIOD = cboLot(pIndex).ItemData(cboLot(pIndex).listindex)
         mReport.c_ORG_NAME = txtOrgName(pIndex).Text

      Case "EMSR704"
         Set mReport = New clsRptEMSR704
         pIndex = 7
         mReport.C_ORG_ID = mskOrgCode(pIndex).tag
         mReport.C_BUDGET_YEAR = txtBudgetYear(pIndex).Text
         If m_strPartTypeID > 0 Then
            mReport.C_PART_TYPE_ID = m_strPartTypeID
         End If
         mReport.c_ORG_CODE = Left$(mskOrgCode(pIndex).Text, 3)
         mReport.c_ORG_NAME = txtOrgName(pIndex).Text

      Case "EMSR705"
         Set mReport = New clsRptEMSR705
         pIndex = 7
         If mskOrgCode(pIndex).tag = "" Then mskOrgCode(pIndex).tag = gUser.Org_ID
         mReport.c_REPORT_ORG_ID = mskOrgCode(pIndex).tag
         mReport.C_BUDGET_YEAR = txtBudgetYear(pIndex).Text
         If m_strPartTypeID > 0 Then
            mReport.C_PART_TYPE_ID = m_strPartTypeID
         End If

      Case "EMSR706"
         Set mReport = New clsRptEMSR706
         pIndex = 6
         mReport.c_REPORT_ORG_ID = mskOrgCode(pIndex).tag
         mReport.C_BUDGET_YEAR = txtBudgetYear(pIndex).Text
         mReport.C_PAYMENT_PERIOD = cboLot(pIndex).ItemData(cboLot(pIndex).listindex)
         If m_strPartTypeID > 0 Then
            mReport.C_PART_TYPE_ID = m_strPartTypeID
         End If
         mReport.c_ORG_NAME = txtOrgName(pIndex).Text

      Case "EMSR707"
         Set mReport = New clsRptEMSR707
         pIndex = 0
         mReport.c_REPORT_ORG_CODE_FR = SmartIIf(mskOrgCode(pIndex).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(pIndex).Text, False))
         mReport.c_REPORT_ORG_CODE_TO = SmartIIf(mskOrgCode(pIndex + 1).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(pIndex + 1).Text, False))
         mReport.C_BUDGET_YEAR = txtBudgetYear(1).Text
         mReport.C_PAYMENT_PERIOD = cboLot(pIndex).ItemData(cboLot(pIndex).listindex)
         mReport.C_PART_TYPE_CODE_FR = txtPTypeCode(0).Text
         mReport.C_PART_TYPE_CODE_TO = txtPTypeCode(1).Text

      Case "EMSR708"
         Set mReport = New clsRptEMSR708
         pIndex = 0
         mReport.c_REPORT_ORG_CODE_FR = SmartIIf(mskOrgCode(pIndex).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(pIndex).Text, False))
         mReport.c_REPORT_ORG_CODE_TO = SmartIIf(mskOrgCode(pIndex + 1).Text = gConstOrgFormat, "", Format_Org(mskOrgCode(pIndex + 1).Text, False))
         mReport.C_BUDGET_YEAR = txtBudgetYear(1).Text
         mReport.C_PAYMENT_PERIOD = cboLot(pIndex).ItemData(cboLot(pIndex).listindex)
         mReport.C_PART_TYPE_CODE_FR = txtPTypeCode(0).Text
         mReport.C_PART_TYPE_CODE_TO = txtPTypeCode(1).Text

      Case "EMSR709"
         Set mReport = New clsRptEMSR709
         mReport.BUDGET_TYPE = gCurrBudgetEquipType
         mReport.ORG_FULLADDRESS_FROM = mskOrg(0).Text & " : " & txtOrgDesc(0).Text

         If mskOrg(1).Text <> gConstOrgFormat Then
            mReport.ORG_FULLADDRESS_TO = mskOrg(1).Text & " : " & txtOrgDesc(1).Text
         Else
            mReport.ORG_FULLADDRESS_TO = mskOrg(0).Text & " : " & txtOrgDesc(0).Text
         End If

         mReport.ORG_FULLCODE_FROM = Replace(Replace(mskOrg(0).Text, "-", ""), "_", "")
         mReport.ORG_FULLCODE_TO = Replace(Replace(mskOrg(1).Text, "-", ""), "_", "")
         mReport.EQ_TYPE_CODE_FROM = txtEq(0).Text
         mReport.EQ_TYPE_CODE_TO = txtEq(1).Text
         mReport.DOC_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
         mReport.DOC_DATE_TO = DateDMY2YMD(mskDate(1).Text)
         mReport.PAY_DATE_FROM = DateDMY2YMD(mskDate(2).Text)
         mReport.PAY_DATE_TO = DateDMY2YMD(mskDate(3).Text)

         If Trim(cboStatus.Text) = cboStatusPay Then
            mReport.Status = "1"
         ElseIf Trim(cboStatus.Text) = cboStatusWait Then
            mReport.Status = "2"
         Else
            mReport.Status = "0"
         End If

      Case "EMSR710"
         Set mReport = New clsRptEMSR710
         mReport.BUDGET_YEAR = txtBudgetYear(0).Text
         mReport.BUDGET_TYPE = gCurrBudgetEquipType

         If mskOrg(2).Text <> gConstOrgFormat Then
            mReport.ORG_FULLADDRESS_FROM = mskOrg(2).Text & " : " & txtOrgDesc(2).Text
         Else
            mReport.ORG_FULLADDRESS_FROM = ""
         End If

         If mskOrg(3).Text <> gConstOrgFormat Then
            mReport.ORG_FULLADDRESS_TO = mskOrg(3).Text & " : " & txtOrgDesc(3).Text
         Else
            If mskOrg(2).Text <> gConstOrgFormat Then
                mReport.ORG_FULLADDRESS_TO = mskOrg(2).Text & " : " & txtOrgDesc(2).Text
            Else
                mReport.ORG_FULLADDRESS_TO = ""
            End If
         End If

         mReport.ORG_FULLCODE_FROM = Replace(Replace(mskOrg(2).Text, "-", ""), "_", "")
         mReport.ORG_FULLCODE_TO = Trim(Replace(Replace(mskOrg(3).Text, "-", ""), "_", ""))

         If Trim(Replace(Replace(mskOrg(3).Text, "-", ""), "_", "")) = "" Then
            mReport.ORG_FULLCODE_TO = Replace(Replace(mskOrg(2).Text, "-", ""), "_", "")
         End If

         mReport.PRINT_ORG = (Check1.value = 1)

      Case "EMSR711"
         pIndex = 11
         Set mReport = New clsRptEMSR711
         mReport.C_BUDGET_YEAR = txtBudgetYear(pIndex).Text

   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "selectclass")
   Err.Raise gErrhandler.LastErrNo, "selectclass", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPType_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmEMSS726.show vbModal
   'getdata[
   If frmEMSS726.Choose Then
      lost_focus_parttype_code = ""
      m_strPartTypeCode = frmEMSS726.TypeCode
      txtPTypeCode(index).Text = frmEMSS726.TypeCode
      txtPTypeName(index).Text = frmEMSS726.TypeName
      m_strPartTypeID = val(frmEMSS726.TypeID)
'      lost_focus_parttype_code = Trim$(txtPTypeCode(Index).Text)
   End If
   ']
   Call Unload(frmEMSS726)
   Set frmEMSS726 = Nothing
BEFORE_EXIT:
'   Call SetMode(Me, iMode)
'   Call SetButton(iMode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdview3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mSCREEN_NO 'SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Frame2.Visible = False

   txtToFile.Locked = True
   lblRepName.BackColor = &HFFFFFF
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me, True, True)
   Call LoadReport
   FlagSelectRpt = False

   cmdView(0).Visible = False
   cmdPrint.Visible = False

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

Private Sub AddItemMonth(pIndex As Long)
On Error GoTo ErrHandle
   Dim i As Integer

   cboMonth(pIndex).Clear
   Call InitializeDateData
   For i = 1 To 12
      cboMonth(pIndex).AddItem (LongMonthTH(i))
      cboMonth(pIndex).ItemData(i - 1) = i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItemMonth")
   Err.Raise gErrhandler.LastErrNo, "AddItemMonth", gErrhandler.LastErrMsg
End Sub
Private Sub AddItemPayment(pIndex As Long)
On Error GoTo ErrHandle
   cboLot(pIndex).Clear
   If gCurrBudgetEquipType = "F" Then
      cboLot(pIndex).AddItem "12"
      cboLot(pIndex).AddItem "24"
   ElseIf gCurrBudgetEquipType = "B" Then
      cboLot(pIndex).AddItem "12"
      cboLot(pIndex).AddItem "24"
   End If
   cboLot(pIndex).ItemData(0) = 12
   cboLot(pIndex).ItemData(1) = 24
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItemPayment")
   Err.Raise gErrhandler.LastErrNo, "AddItemPayment", gErrhandler.LastErrMsg
End Sub

Private Sub LoadReport()
On Error GoTo ErrHandle

   Dim i As Long

   TreeReport.Nodes.Clear
   TreeReport.Nodes.Add , tvwFirst, "EMSS714", "รายงาน"

   With TreeReport

      '1****
      .Nodes.Add "EMSS714", tvwChild, "EMSR701", (i + 1) & ". รายงานสรุปวัสดุประจำเดือน"
      i = i + 1

      '2****
      .Nodes.Add "EMSS714", tvwChild, "EMSR702", (i + 1) & ". บัญชีวัสดุ"
      i = i + 1

      '3****
      .Nodes.Add "EMSS714", tvwChild, "EMSR703", (i + 1) & ". บัตรคุมพัสดุ"
      i = i + 1

      '4****
      .Nodes.Add "EMSS714", tvwChild, "EMSR704", (i + 1) & ". รายงานสรุปยอดคงเหลือของพัสดุที่ ต่ำกว่าระดับที่กำหนด"
      i = i + 1

      '5****
      .Nodes.Add "EMSS714", tvwChild, "EMSR705", (i + 1) & ". บัญชีตรวจสอบพัสดุคงคลังประจำปี"
      i = i + 1

      '6****
      .Nodes.Add "EMSS714", tvwChild, "EMSR706", (i + 1) & ". รายงานสรุปวัสดุประจำงวด"
      i = i + 1

      '7****
      .Nodes.Add "EMSS714", tvwChild, "EMSR707", (i + 1) & ". บัญชีรายการพัสดุคงเหลือประจำงวด เรียงตามศูนย์เครื่องจักรกล"
      i = i + 1

      '8****
      .Nodes.Add "EMSS714", tvwChild, "EMSR708", (i + 1) & ". บัญชีรายการพัสดุคงเหลือประจำงวด เรียงตามประเภทพัสดุ"
      i = i + 1

      '9****
      .Nodes.Add "EMSS714", tvwChild, "EMSR709", (i + 1) & ". รายงานสรุปใบสั่งจ่ายน้ำมัน"
      i = i + 1

      '10****
      .Nodes.Add "EMSS714", tvwChild, "EMSR710", (i + 1) & ". รายงานสรุปราคาพัสดุคงเหลือตามประเภทพัสดุ"
      i = i + 1

      '11****
      .Nodes.Add "EMSS714", tvwChild, "EMSR711", (i + 1) & ". รายงานสรุปผลการตรวจสอบพัสดุคงคลัง"
      i = i + 1

   End With
   Call SetTreePermission(mSCREEN_NO, TreeReport, gCurrBudgetEquipType)

   TreeReport.Nodes(1).Expanded = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   Err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS714 = Nothing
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

Private Sub LoadPermissionToTree()
   Dim i As Integer
   Dim j As Long
   Dim blnErr As Boolean
   Dim aPermission() As Type_Permission
   If Not SEC_GetPermission(SCREEN_ID & "-" & gCurrBudgetEquipType, aPermission) Then
      blnErr = True
   End If
   For i = 1 To TreeReport.Nodes.count
      If blnErr Then 'Cannot get permission
         TreeReport.Nodes(i).tag = gPERMISSION_DISABLED
      Else
         For j = LBound(aPermission()) To UBound(aPermission()) 'Find that Ctrl have permission ?
            If TreeReport.Nodes(i).Key & "-" & gCurrBudgetEquipType = aPermission(j).ObjectCode Then
               TreeReport.Nodes(i).tag = aPermission(j).Status
               Exit For
            End If
         Next j
      End If
   Next i
End Sub

Private Sub TreenReportClick()
On Error GoTo ErrHandle
   Dim i As Integer
'   If Left$(TreeReport.Nodes(TreeReport.SelectedItem.Index).tag, 1) = gPERMISSION_DISABLED Then
'      cmdView(0).enabled = False
'      cmdPrint.enabled = False
'      'GoTo BEFORE_EXIT
'   Else
   cmdView(0).Visible = True
   cmdPrint.Visible = True
   cmdView(0).Enabled = cBoolTag(TreeReport.Nodes(TreeReport.SelectedItem.index).tag)
   cmdPrint.Enabled = cBoolTag(TreeReport.Nodes(TreeReport.SelectedItem.index).tag)
   Frame2.Visible = False
   lblReport.Caption = "รายงาน"
   lblRepName.Caption = ""

   chkToFile.Enabled = True
   chkToFile.value = 0
   txtToFile.Text = ""
   'Hide
   'For i = 0 To 1
   '   Frame3(i).Top = 300
   '   Frame3(i).Visible = False
   'Next
'   Frame3.Top = 300
   Frame3.Visible = False
   Frame4.Visible = False
   Frame5.Visible = False
   Frame6.Visible = False
   Frame7.Visible = False
   Frame8.Visible = False
   Frame9.Visible = False
   Frame10.Visible = False
   Frame11.Visible = False
   mCurrent_Key_Report = TreeReport.SelectedItem.Key
   Call ClearField
   Select Case mCurrent_Key_Report 'treeReport.SelectedItem.Key
      Case "EMSR701"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call AddItemMonth(3)
         Call settxtYear(3)
         Call settxtPTypeCode(3)
         Frame3.Visible = True
         Call setFrame(Frame3)
         cboMonth(3).listindex = val(mID$(Left(gCurrentDateTime, 10), 6, 2)) - (1) 'Index Start from 0
         mLock.UnlockUI

         txtBudgetYear(3).Text = gUser.Default_Budget_Year
         mskOrgCode(3).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(3).Text = gUser.Org_Name
         mskOrgCode(3).tag = gUser.Org_ID

         If cboMonth(3).Enabled Then cboMonth(3).SetFocus
         FlagSelectRpt = True

     Case "EMSR702"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call AddItemPayment(4)
         Call settxtYear(4)
         Call settxtPTypeCode(4)
         Call settxtPartCode(4)
         Frame4.Visible = True
         Call setFrame(Frame4)
         mLock.UnlockUI

         txtBudgetYear(4).Text = gUser.Default_Budget_Year
         mskOrgCode(4).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(4).Text = gUser.Org_Name
         mskOrgCode(4).tag = gUser.Org_ID

         If txtBudgetYear(4).Enabled Then txtBudgetYear(4).SetFocus
         FlagSelectRpt = True

      Case "EMSR703"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call AddItemPayment(4)
         Call settxtYear(4)
         Call settxtPTypeCode(4)
         Call settxtPartCode(4)
         Frame4.Visible = True
         Call setFrame(Frame4)
         mLock.UnlockUI

         txtBudgetYear(4).Text = gUser.Default_Budget_Year
         mskOrgCode(4).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(4).Text = gUser.Org_Name
         mskOrgCode(4).tag = gUser.Org_ID

         If txtBudgetYear(4).Enabled Then txtBudgetYear(4).SetFocus
         FlagSelectRpt = True

      Case "EMSR704"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call settxtYear(7)
         Call settxtPTypeCode(7)
         lblorgCode7.ForeColor = &HFF0000
         Frame7.Visible = True
         Call setFrame(Frame7)
         mLock.UnlockUI

         txtBudgetYear(7).Text = gUser.Default_Budget_Year
         mskOrgCode(7).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(7).Text = gUser.Org_Name
         mskOrgCode(7).tag = gUser.Org_ID

         If txtBudgetYear(7).Enabled Then txtBudgetYear(7).SetFocus
         FlagSelectRpt = True

      Case "EMSR705"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call settxtYear(7)
         Call settxtPTypeCode(7)
         lblorgCode7.ForeColor = &HFF0000
         Frame7.Visible = True
         Call setFrame(Frame7)
         mLock.UnlockUI

         txtBudgetYear(7).Text = gUser.Default_Budget_Year
         mskOrgCode(7).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(7).Text = gUser.Org_Name
         mskOrgCode(7).tag = gUser.Org_ID

         If txtBudgetYear(7).Enabled Then txtBudgetYear(7).SetFocus
         FlagSelectRpt = True

      Case "EMSR706"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call AddItemPayment(6)
         Call settxtYear(6)
         Call settxtPTypeCode(6)
         lblOrgCode.ForeColor = &HFF0000
         Frame6.Visible = True
         Call setFrame(Frame6)
         mLock.UnlockUI

         txtBudgetYear(6).Text = gUser.Default_Budget_Year
         mskOrgCode(6).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(6).Text = gUser.Org_Name
         mskOrgCode(6).tag = gUser.Org_ID

         If txtBudgetYear(6).Enabled Then txtBudgetYear(6).SetFocus
         FlagSelectRpt = True

      Case "EMSR707"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call AddItemPayment(0)
         Call settxtYear(1)
         Call settxtPTypeCode(0)
         Call settxtPTypeCode(1)
         Frame10.Visible = True
         Call setFrame(Frame10)
         mLock.UnlockUI

         txtBudgetYear(1).Text = gUser.Default_Budget_Year
         mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(0).Text = gUser.Org_Name
         mskOrgCode(0).tag = gUser.Org_ID

         If txtBudgetYear(1).Enabled Then txtBudgetYear(1).SetFocus
         FlagSelectRpt = True

      Case "EMSR708"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call AddItemPayment(0)
         Call settxtYear(1)
         Call settxtPTypeCode(0)
         Call settxtPTypeCode(1)
         Frame10.Visible = True
         Call setFrame(Frame10)
         mLock.UnlockUI

         txtBudgetYear(1).Text = gUser.Default_Budget_Year
         mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName(0).Text = gUser.Org_Name
         mskOrgCode(0).tag = gUser.Org_ID

         If txtBudgetYear(1).Enabled Then txtBudgetYear(1).SetFocus
         FlagSelectRpt = True

      Case "EMSR709"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         lblOrgCode.ForeColor = &H0
         Frame8.Visible = True
         Call setFrame(Frame8)
         mLock.UnlockUI

         cboStatus.Clear
         Call AddItem
         cboStatus.listindex = 0
         mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgDesc(0).Text = gUser.Org_Name
         mskOrg(0).tag = gUser.Org_ID

         If mskOrg(0).Enabled Then mskOrg(0).SetFocus
         FlagSelectRpt = True

      Case "EMSR710"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         lblOrgCode.ForeColor = &H0
         Frame9.Visible = True
         Call setFrame(Frame9)
         mLock.UnlockUI

         txtBudgetYear(0).Text = gUser.Default_Budget_Year
         mskOrg(2).Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgDesc(2).Text = gUser.Org_Name
         mskOrg(2).tag = gUser.Org_ID
         Check1.value = 1

         If txtBudgetYear(0).Enabled Then txtBudgetYear(0).SetFocus

         FlagSelectRpt = True

      Case "EMSR711"
         Frame2.Visible = True
         lblReport.Caption = TreeReport.SelectedItem.Text & "(" & mCurrent_Key_Report & ")"
         Call settxtYear(11)
         Frame11.Visible = True
         Call setFrame(Frame11)
         mLock.UnlockUI

         txtBudgetYear(11).Text = gUser.Default_Budget_Year
         If txtBudgetYear(11).Enabled Then txtBudgetYear(11).SetFocus
         FlagSelectRpt = True

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub

Private Sub settxtYear(pIndex As Long)
   txtBudgetYear(pIndex).maxLength = 4
   txtBudgetYear(pIndex).InputStyle = eNumberOnly
   txtBudgetYear(pIndex).Width = 735
End Sub

Private Sub settxtPTypeCode(pIndex As Long)
   txtPTypeCode(pIndex).maxLength = 2
End Sub

Private Sub settxtPartCode(pIndex As Long)
   txtPartCode(pIndex).maxLength = 20
End Sub

Private Sub setFrame(fmeall As Frame)
   fmeall.Height = 4035
   fmeall.Left = 120
   fmeall.Top = 480
   fmeall.Width = 5115
   fmeall.BackColor = &HC0FFFF
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is OptionButton Then
         obj.value = False
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = Replace(obj.Mask, "#", "_")
      End If
'      If TypeOf obj Is ComboBox Then
'         obj.List (-1)
'      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCode_Change(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtOrgName(index).Text = ""
   mskOrgCode(index).tag = ""

   If index = 4 Then
      txtPartCode(index).Text = ""
      txtPartName(index).Text = ""
      m_strPartID = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode3_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgCode(index).Text = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode(index), , "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode(index).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode(index), txtOrgName(index), "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode(index).SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_OrgAddress(txt.Text, False)
   aData(0) = mID(sDataOrg, 1, 3)
   aData(1) = mID(sDataOrg, 4, 2)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E1_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT

   txt.tag = gSASc.SASDGetValue(rcode, "ORG_ID")
   txtName.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataORG")
   Err.Raise gErrhandler.LastErrNo, "LoadDataORG", gErrhandler.LastErrMsg
End Function

Private Sub treeReport_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call TreenReportClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrandCode_Change(index As Integer)
On Error GoTo ErrHandle
   If mOldBrandCode <> txtBrandCode(index).Text Then
      mOldBrandCode = txtBrandCode(index).Text
      txtBrandName(index).Text = ""
      mMake_ID = 0
      'kam comment 24/06/2547
      If lost_focus_partcode <> "" Then
         lost_focus_partcode = ""
         Call ClearSubField(index)
      End If
'      If lost_focus_parttype_code <> "" Then
'         lost_focus_parttype_code = ""
'         Call ClearSubField(Index)
'      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBrandcode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBrandCode_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If Len(Trim$(txtBrandCode(index).Text)) = 0 Then
         Call MsgBox(GetMsg(Missing_Data, lblBrand.Caption))
         txtBrandCode(index).SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not E6_GetMake(index) Then
         GoTo BEFORE_EXIT
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBrandcode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Click(index As Integer)
On Error GoTo ErrHandle
   txtEqDesc(index).Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_GotFocus(index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEq(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sMsgCaption As String
   If index = 0 Then
     sMsgCaption = "รหัสประเภทเครื่องจักรจาก"
   ElseIf index = 1 Then
     sMsgCaption = "รหัสประเภทเครื่องจักรถึง"
   End If
   If KeyCode = vbKeyReturn Then
      If Trim$(txtEq(index).Text) <> "" Then
         If Not Check_Type_machine(txtEq(index), sMsgCaption) Then GoTo BEFORE_EXIT
         If Not GetEQ_Type_Code(txtEq(index), txtEqDesc(index), sMsgCaption) Then GoTo BEFORE_EXIT
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_819_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Type_machine(txtEqType As SmartTextBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
   Check_Type_machine = False
   If Len(txtEqType.Text) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   Err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sEQ_Type As String
   Dim pData(1) As String
   Dim mServiceName As String
   GetEQ_Type_Code = False

   sEQ_Type = Trim$(txtEqType.Text)

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

   mServiceName = "E1_GetEquipType"
   If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      txtDescEqType.Text = ""
      Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   pData(0) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   pData(1) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME_EN")
   txtDescEqType.Text = pData(0)
   GetEQ_Type_Code = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Sub txtPartCode_Change(index As Integer)
On Error GoTo ErrHandle

   If lost_focus_partcode <> "" Then
      lost_focus_partcode = ""
'      lost_focus_parttype_code = ""
'      lost_focus_makecode = ""
'      Call ClearSubField(Index)
      m_strPartID = ""
      txtPartName(index).Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If txtPartCode(index).Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPartCode(index))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 Then
      If Trim$(txtPartCode(index).Text) = "" Then
'         Call ClearPartType
         mLock.UnlockUI
         If txtPartCode(index).Enabled And txtPartCode(index).Visible Then
            txtPartCode(index).SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         'Validate
         If mMake_ID = 0 Then
            MsgBox "กรุณากรอกข้อมูลรหัสยี่ห้อพัสดุก่อน", vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            txtBrandCode(index).SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not E6_GetPart(index) Then
'            Call ClearPartType
            mLock.UnlockUI
            If txtPartCode(index).Enabled And txtPartCode(index).Visible Then
               txtPartCode(index).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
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

Private Sub txtPTypeCode_Change(index As Integer)
On Error GoTo ErrHandle

   txtPTypeName(index).Text = ""
   m_strPartTypeID = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If txtPTypeCode(index).Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtPTypeCode(index))
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 Then
      If Trim$(txtPTypeCode(index).Text) = "" Then
'         Call ClearPartType
         mLock.UnlockUI
         If txtPTypeCode(index).Enabled And txtPTypeCode(index).Visible Then
            txtPTypeCode(index).SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If Not GetPartType(index) Then
'            Call ClearPartType
            mLock.UnlockUI
            If txtPTypeCode(index).Enabled And txtPTypeCode(index).Visible Then
               txtPTypeCode(index).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetPartType(pIndex) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim lngOutCode As Long
   Dim sData As String
   Dim sCode As String
   Dim sOutput As String

   GetPartType = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtPTypeCode(pIndex).Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetPartType", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data

   txtPTypeCode(pIndex).Text = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   txtPTypeName(pIndex).Text = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   m_strPartTypeID = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_ID[0]")

   GetPartType = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetPartType")
   Err.Raise gErrhandler.LastErrNo, "GetPartType", gErrhandler.LastErrMsg
End Function

Private Function E6_GetPart(pIndex) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim lngOutCode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sPCode As String
   Dim sMID As String

   E6_GetPart = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sMID = mMake_ID
   sPCode = txtPartCode(pIndex).Text

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "PART_ID", m_strPartID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MAKE_ID", sMID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", SmartIIf(Len(mskOrgCode(pIndex).tag) = 0, gUser.Org_ID, mskOrgCode(pIndex).tag)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data

   lost_focus_partcode = ""
   lost_focus_parttype_code = ""

   txtPartCode(pIndex).tag = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   m_strPartID = gSASc.SASDGetValue(lngOutCode, "PART_ID[0]")
   txtPartName(pIndex).Text = gSASc.SASDGetValue(lngOutCode, "PART_NAME[0]")
   txtPTypeCode(pIndex).Text = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_CODE[0]")
   txtPTypeName(pIndex).Text = gSASc.SASDGetValue(lngOutCode, "PART_TYPE_NAME[0]")
   'txtUnitCount.Text = gSASc.SASDGetValue(lngOutCode, "UNIT_SHORT_NAME[0]")

   lost_focus_partcode = txtPartCode(pIndex).Text

   E6_GetPart = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_GetPart")
   Err.Raise gErrhandler.LastErrNo, "E6_GetPart", gErrhandler.LastErrMsg
End Function

Private Function E6_GetMake(index As Integer) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim lngOutCode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sID As String
   Dim o_Make As clsMake

   E6_GetMake = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sID = Trim$(txtBrandCode(index).Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_GetMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDShow_Return_Get(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If

   mMake_ID = gSASc.SASDGetValue(lngOutCode, "MAKE_ID[0]")
   txtBrandCode(index).Text = gSASc.SASDGetValue(lngOutCode, "MAKE_CODE[0]")
   txtBrandName(index).Text = gSASc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")

   E6_GetMake = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E6_GetMake")
   Err.Raise gErrhandler.LastErrNo, "E6_GetMake", gErrhandler.LastErrMsg
End Function

Private Sub ClearSubField(index As Integer)
On Error GoTo ErrHandle
   txtPartCode(index).Text = ""
   txtPartName(index).Text = ""
   'txtBrandcode(Index).Text = ""
   txtBrandName(index).Text = ""
'   txtPTypeCode(Index).Text = ""
'   txtPTypeName(Index).Text = ""
'   txtQUANTITY.Text = ""
'   txtUnitCount.Text = ""
   mMake_ID = 0
   m_strPartID = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubField")
   Err.Raise gErrhandler.LastErrNo, "ClearSubField", gErrhandler.LastErrMsg
End Sub

Private Sub AddItem()
   cboStatus.AddItem (cboStatusAll)
   cboStatus.AddItem (cboStatusPay)
   cboStatus.AddItem (cboStatusWait)
End Sub
