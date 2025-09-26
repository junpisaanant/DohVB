VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS160 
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   7200
      TabIndex        =   0
      Top             =   6660
      Width           =   1455
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "นำลง File"
      Height          =   375
      Left            =   7200
      TabIndex        =   240
      Top             =   6660
      Width           =   1454
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   26
      Top             =   0
      Width           =   11715
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5500
         Left            =   5640
         TabIndex        =   29
         Top             =   935
         Width           =   5955
         Begin VB.Frame fraACCR131 
            BackColor       =   &H00C0FFFF&
            Height          =   3135
            Left            =   120
            TabIndex        =   221
            Top             =   960
            Width           =   5660
            Begin EMS.ComboSelect cboExpName 
               Height          =   315
               Left            =   1260
               TabIndex        =   228
               Top             =   1020
               Width           =   4245
               _ExtentX        =   7488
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
            Begin VB.ComboBox cboReportType 
               Height          =   315
               Left            =   3440
               Style           =   2  'Dropdown List
               TabIndex        =   223
               Top             =   300
               Width           =   2070
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   3
               Left            =   5115
               Style           =   1  'Graphical
               TabIndex        =   227
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   2
               Left            =   2420
               Style           =   1  'Graphical
               TabIndex        =   225
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdOrg 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   2000
               TabIndex        =   230
               Top             =   1380
               Width           =   375
            End
            Begin VB.CommandButton cmdOrg 
               Caption         =   "..."
               Height          =   315
               Index           =   1
               Left            =   2000
               TabIndex        =   232
               Top             =   1740
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   0
               Left            =   2400
               TabIndex        =   233
               Top             =   1380
               Width           =   3120
               _ExtentX        =   5503
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Left            =   1260
               TabIndex        =   229
               Top             =   1380
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtBgYear 
               Height          =   315
               Left            =   1260
               TabIndex        =   222
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtOrgName 
               Height          =   315
               Index           =   1
               Left            =   2400
               TabIndex        =   234
               Top             =   1740
               Width           =   3120
               _ExtentX        =   5503
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Index           =   1
               Left            =   1260
               TabIndex        =   231
               Top             =   1740
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   2
               Left            =   1260
               TabIndex        =   224
               Top             =   660
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   3
               Left            =   3960
               TabIndex        =   226
               Top             =   660
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label52 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "รูปแบบรายงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   2300
               TabIndex        =   242
               Top             =   360
               Width           =   1065
            End
            Begin VB.Label Label50 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3690
               TabIndex        =   241
               Top             =   720
               Width           =   180
            End
            Begin VB.Label Label42 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "สิ้นสุด ณ วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   210
               TabIndex        =   239
               Top             =   720
               Width           =   945
            End
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าใช้จ่าย"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   510
               TabIndex        =   238
               Top             =   1080
               Width           =   645
            End
            Begin VB.Label Label49 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   975
               TabIndex        =   237
               Top             =   1800
               Width           =   180
            End
            Begin VB.Label Label46 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   465
               TabIndex        =   236
               Top             =   1440
               Width           =   690
            End
            Begin VB.Label Label41 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   285
               TabIndex        =   235
               Top             =   360
               Width           =   870
            End
         End
         Begin VB.Frame fraACCR106 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   118
            Top             =   270
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch8 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   63
               Top             =   1050
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch7 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   61
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   1
               Left            =   4155
               Style           =   1  'Graphical
               TabIndex        =   59
               Top             =   300
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR106 
               Height          =   315
               Left            =   2475
               TabIndex        =   62
               Top             =   660
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR106 
               Height          =   315
               Left            =   1260
               TabIndex        =   60
               Top             =   675
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr106 
               Height          =   315
               Left            =   1260
               TabIndex        =   57
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtOrgName2R106 
               Height          =   315
               Left            =   2490
               TabIndex        =   65
               Top             =   1050
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCode2R106 
               Height          =   315
               Left            =   1260
               TabIndex        =   64
               Top             =   1050
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   1
               Left            =   2970
               TabIndex        =   58
               Top             =   300
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   122
               Top             =   360
               Width           =   915
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2370
               TabIndex        =   121
               Top             =   330
               Width           =   495
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   150
               TabIndex        =   120
               Top             =   750
               Width           =   1065
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   119
               Top             =   1080
               Width           =   405
            End
         End
         Begin VB.Frame fraACCR112 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   145
            Top             =   1020
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr112 
               Height          =   315
               Left            =   3840
               Style           =   2  'Dropdown List
               TabIndex        =   148
               Top             =   330
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearAccr112 
               Height          =   315
               Left            =   1560
               TabIndex        =   146
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label28 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   149
               Top             =   390
               Width           =   975
            End
            Begin VB.Label Label27 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2760
               TabIndex        =   147
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR111 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   142
            Top             =   1050
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr111 
               Height          =   315
               Left            =   1560
               TabIndex        =   143
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   144
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR110 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   139
            Top             =   1050
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr110 
               Height          =   315
               Left            =   1560
               TabIndex        =   140
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label25 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   141
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR109 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   133
            Top             =   1050
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr109 
               Height          =   315
               Left            =   3840
               Style           =   2  'Dropdown List
               TabIndex        =   135
               Top             =   330
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearAccr109 
               Height          =   315
               Left            =   1560
               TabIndex        =   134
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label24 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2760
               TabIndex        =   138
               Top             =   390
               Width           =   975
            End
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   136
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR108 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   130
            Top             =   1050
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr108 
               Height          =   315
               Left            =   1560
               TabIndex        =   131
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label20 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   132
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR107 
            BackColor       =   &H00C0FFFF&
            Height          =   945
            Left            =   150
            TabIndex        =   128
            Top             =   1020
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr107 
               Height          =   315
               Left            =   1560
               TabIndex        =   207
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label22 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   129
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR105 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   113
            Top             =   1650
            Width           =   5655
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   0
               Left            =   4155
               Style           =   1  'Graphical
               TabIndex        =   50
               Top             =   300
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch5 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   52
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch6 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   55
               Top             =   1050
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR105 
               Height          =   315
               Left            =   2475
               TabIndex        =   53
               Top             =   660
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR105 
               Height          =   315
               Left            =   1260
               TabIndex        =   51
               Top             =   675
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr105 
               Height          =   315
               Left            =   1260
               TabIndex        =   48
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtOrgName2R105 
               Height          =   315
               Left            =   2490
               TabIndex        =   56
               Top             =   1050
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCode2R105 
               Height          =   315
               Left            =   1260
               TabIndex        =   54
               Top             =   1050
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   315
               Index           =   0
               Left            =   2970
               TabIndex        =   49
               Top             =   300
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00400000&
               Height          =   255
               Left            =   780
               TabIndex        =   117
               Top             =   1080
               Width           =   405
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   150
               TabIndex        =   116
               Top             =   750
               Width           =   1065
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2370
               TabIndex        =   115
               Top             =   330
               Width           =   495
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   114
               Top             =   360
               Width           =   915
            End
         End
         Begin VB.Frame fraACCR104 
            BackColor       =   &H00C0FFFF&
            Height          =   1215
            Left            =   150
            TabIndex        =   109
            Top             =   750
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch4 
               Caption         =   "..."
               Height          =   315
               Left            =   2070
               TabIndex        =   44
               Top             =   330
               Width           =   375
            End
            Begin VB.ComboBox cboMonthAccr104 
               Height          =   315
               Left            =   3810
               Style           =   2  'Dropdown List
               TabIndex        =   47
               Top             =   750
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtOrgNameR104 
               Height          =   315
               Left            =   2490
               TabIndex        =   45
               Top             =   330
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR104 
               Height          =   315
               Left            =   1290
               TabIndex        =   43
               Top             =   345
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr104 
               Height          =   315
               Left            =   1290
               TabIndex        =   46
               Top             =   750
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   112
               Top             =   810
               Width           =   975
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2610
               TabIndex        =   111
               Top             =   780
               Width           =   1095
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   180
               TabIndex        =   110
               Top             =   360
               Width           =   1065
            End
         End
         Begin VB.Frame fraACCR103 
            BackColor       =   &H00C0FFFF&
            Height          =   1215
            Left            =   150
            TabIndex        =   105
            Top             =   750
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr103 
               Height          =   315
               Left            =   3810
               Style           =   2  'Dropdown List
               TabIndex        =   42
               Top             =   750
               Width           =   1485
            End
            Begin VB.CommandButton cmdOrgSearch3 
               Caption         =   "..."
               Height          =   315
               Left            =   2070
               TabIndex        =   39
               Top             =   330
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR103 
               Height          =   315
               Left            =   2505
               TabIndex        =   40
               Top             =   330
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR103 
               Height          =   315
               Left            =   1290
               TabIndex        =   38
               Top             =   345
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr103 
               Height          =   315
               Left            =   1290
               TabIndex        =   41
               Top             =   750
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   180
               TabIndex        =   108
               Top             =   390
               Width           =   1065
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2610
               TabIndex        =   107
               Top             =   780
               Width           =   1095
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   106
               Top             =   810
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR101 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   98
            Top             =   270
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch2 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   36
               Top             =   1050
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch1 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   33
               Top             =   660
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR101 
               Height          =   315
               Left            =   2490
               TabIndex        =   34
               TabStop         =   0   'False
               Top             =   660
               Width           =   2760
               _ExtentX        =   4868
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR101 
               Height          =   315
               Left            =   1260
               TabIndex        =   32
               Top             =   675
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr101 
               Height          =   315
               Left            =   1260
               TabIndex        =   30
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtSendNoAccr101 
               Height          =   315
               Left            =   2520
               TabIndex        =   31
               Top             =   270
               Width           =   555
               _ExtentX        =   979
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
               MaxValue        =   99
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
            Begin EMS.SmartTextBox txtOrgName2R101 
               Height          =   315
               Left            =   2490
               TabIndex        =   37
               TabStop         =   0   'False
               Top             =   1050
               Width           =   2760
               _ExtentX        =   4868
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCode2R101 
               Height          =   315
               Left            =   1260
               TabIndex        =   35
               Top             =   1050
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   285
               TabIndex        =   104
               Top             =   360
               Width           =   870
            End
            Begin VB.Label Label89 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ครั้งที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2070
               TabIndex        =   101
               Top             =   330
               Width           =   375
            End
            Begin VB.Label Label90 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   525
               TabIndex        =   100
               Top             =   750
               Width           =   690
            End
            Begin VB.Label Label93 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1005
               TabIndex        =   99
               Top             =   1080
               Width           =   180
            End
         End
         Begin VB.Frame fraACCR102 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   163
            Top             =   270
            Width           =   5655
            Begin VB.CheckBox chkOptionAccr102 
               BackColor       =   &H00C0FFFF&
               Caption         =   "แสดงเฉพาะหน่วยงานที่มีการจัดสรรเงินฯ"
               Height          =   375
               Left            =   2070
               TabIndex        =   166
               Top             =   270
               Width           =   3225
            End
            Begin VB.CommandButton cmdOrgSearch11 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   168
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch12 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   170
               Top             =   1050
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR102 
               Height          =   315
               Left            =   2505
               TabIndex        =   164
               Top             =   660
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeR102 
               Height          =   315
               Left            =   1260
               TabIndex        =   167
               Top             =   675
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccr102 
               Height          =   315
               Left            =   1260
               TabIndex        =   165
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtOrgName2R102 
               Height          =   315
               Left            =   2490
               TabIndex        =   171
               Top             =   1050
               Width           =   2760
               _ExtentX        =   4868
               _ExtentY        =   556
               BackColor       =   14737632
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCode2R102 
               Height          =   315
               Left            =   1260
               TabIndex        =   169
               Top             =   1050
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label37 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   174
               Top             =   1080
               Width           =   405
            End
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   150
               TabIndex        =   173
               Top             =   750
               Width           =   1065
            End
            Begin VB.Label Label30 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   172
               Top             =   360
               Width           =   915
            End
         End
         Begin VB.Frame fraACCR125 
            BackColor       =   &H00C0FFFF&
            Height          =   1755
            Left            =   150
            TabIndex        =   175
            Top             =   210
            Width           =   5655
            Begin VB.CommandButton cmdOrgSrhR125 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   178
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdCalenR125 
               Height          =   315
               Index           =   0
               Left            =   2400
               Style           =   1  'Graphical
               TabIndex        =   177
               Top             =   1050
               Width           =   375
            End
            Begin VB.CommandButton cmdCalenR125 
               Height          =   315
               Index           =   1
               Left            =   4380
               Style           =   1  'Graphical
               TabIndex        =   176
               Top             =   1050
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR125 
               Height          =   315
               Left            =   2490
               TabIndex        =   179
               Top             =   660
               Width           =   2760
               _ExtentX        =   4868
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
            Begin MSMask.MaskEdBox mskOrgCodeR125 
               Height          =   315
               Left            =   1260
               TabIndex        =   180
               Top             =   675
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtBudgetYearR125 
               Height          =   315
               Left            =   1260
               TabIndex        =   181
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin MSMask.MaskEdBox mskDateR125 
               Height          =   315
               Index           =   0
               Left            =   1260
               TabIndex        =   182
               Top             =   1050
               Width           =   1110
               _ExtentX        =   1958
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDateR125 
               Height          =   315
               Index           =   1
               Left            =   3240
               TabIndex        =   183
               Top             =   1050
               Width           =   1110
               _ExtentX        =   1958
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   285
               TabIndex        =   187
               Top             =   360
               Width           =   870
            End
            Begin VB.Label Label39 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   525
               TabIndex        =   186
               Top             =   750
               Width           =   690
            End
            Begin VB.Label Label38 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "วันที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   870
               TabIndex        =   185
               Top             =   1110
               Width           =   315
            End
            Begin VB.Label Label40 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2985
               TabIndex        =   184
               Top             =   1110
               Width           =   180
            End
         End
         Begin VB.Frame fraACCR122_124 
            BackColor       =   &H00C0FFFF&
            Height          =   945
            Left            =   150
            TabIndex        =   158
            Top             =   930
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr122_124 
               Height          =   315
               Left            =   3810
               Style           =   2  'Dropdown List
               TabIndex        =   161
               Top             =   360
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearAccr122_124 
               Height          =   315
               Left            =   1290
               TabIndex        =   159
               Top             =   330
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label Label34 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   162
               Top             =   390
               Width           =   975
            End
            Begin VB.Label Label33 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   2610
               TabIndex        =   160
               Top             =   390
               Width           =   1095
            End
         End
         Begin VB.Frame fraACCR114_121 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   155
            Top             =   1050
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr114_121 
               Height          =   315
               Left            =   1560
               TabIndex        =   156
               Top             =   330
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label29 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   157
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame fraACCF102 
            BackColor       =   &H00C0FFFF&
            Height          =   1035
            Left            =   150
            TabIndex        =   150
            Top             =   450
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccf102 
               Height          =   315
               Left            =   1260
               TabIndex        =   151
               Top             =   420
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtSendNoAccf102 
               Height          =   315
               Left            =   2580
               TabIndex        =   152
               Top             =   420
               Width           =   525
               _ExtentX        =   926
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin VB.Label Label31 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "งวดที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1350
               TabIndex        =   153
               Top             =   480
               Width           =   1095
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   154
               Top             =   480
               Width           =   915
            End
         End
         Begin VB.Frame fraACCF101 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   123
            Top             =   270
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch9 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   69
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch10 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   72
               Top             =   1050
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameF101 
               Height          =   315
               Left            =   2490
               TabIndex        =   70
               TabStop         =   0   'False
               Top             =   660
               Width           =   2760
               _ExtentX        =   4868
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCodeF101 
               Height          =   315
               Left            =   1260
               TabIndex        =   68
               Top             =   675
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox txtYearAccf101 
               Height          =   315
               Left            =   1260
               TabIndex        =   66
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtSendNoAccf101 
               Height          =   315
               Left            =   2520
               TabIndex        =   67
               Top             =   270
               Width           =   555
               _ExtentX        =   979
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
               InputStyle      =   1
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
            Begin EMS.SmartTextBox txtOrgName2F101 
               Height          =   315
               Left            =   2490
               TabIndex        =   73
               TabStop         =   0   'False
               Top             =   1050
               Width           =   2760
               _ExtentX        =   4868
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
               Text            =   "ศูนย์สร้างทางลำปาง"
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin MSMask.MaskEdBox mskOrgCode2F101 
               Height          =   315
               Left            =   1260
               TabIndex        =   71
               Top             =   1050
               Width           =   720
               _ExtentX        =   1270
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   127
               Top             =   1080
               Width           =   405
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   150
               TabIndex        =   126
               Top             =   750
               Width           =   1065
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ครั้งที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1350
               TabIndex        =   125
               Top             =   330
               Width           =   1095
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   124
               Top             =   360
               Width           =   915
            End
         End
         Begin VB.Frame fraHRptType2 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ข้อมูลส่วนหัวรายงาน"
            Height          =   3555
            Left            =   150
            TabIndex        =   191
            Top             =   1290
            Width           =   5655
            Begin VB.Frame fraHRptType2D3 
               BackColor       =   &H00C0FFFF&
               Caption         =   "บัญชีผู้ขอโอน"
               Height          =   1065
               Left            =   150
               TabIndex        =   200
               Top             =   2370
               Width           =   5355
               Begin EMS.SmartTextBox txtHT2D3Name 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   86
                  Top             =   270
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin EMS.SmartTextBox txtHT2D3Code 
                  Height          =   315
                  Left            =   1650
                  TabIndex        =   87
                  Top             =   660
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtHT2D3Area 
                  Height          =   315
                  Left            =   3900
                  TabIndex        =   88
                  Top             =   660
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin VB.Label lblHT2D3Area 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รหัสบัญชีย่อย"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   2850
                  TabIndex        =   203
                  Top             =   690
                  Width           =   975
               End
               Begin VB.Label lblHT2D3Code 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รหัสบัญชีแยกประเภท"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   90
                  TabIndex        =   202
                  Top             =   690
                  Width           =   1515
               End
               Begin VB.Label lblHT2D3Name 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ชื่อ"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   810
                  TabIndex        =   201
                  Top             =   330
                  Width           =   225
               End
            End
            Begin VB.Frame fraHRptType2D2 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วนราชการเจ้าของบัญชี"
               Height          =   1065
               Left            =   150
               TabIndex        =   196
               Top             =   1290
               Width           =   5355
               Begin EMS.SmartTextBox txtHT2D2Name 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   83
                  Top             =   270
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin EMS.SmartTextBox txtHT2D2Code 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   84
                  Top             =   660
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtHT2D2Area 
                  Height          =   315
                  Left            =   3900
                  TabIndex        =   85
                  Top             =   660
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin VB.Label lblHT2D2Name 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ชื่อ"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   810
                  TabIndex        =   199
                  Top             =   330
                  Width           =   225
               End
               Begin VB.Label lblHT2D2Code 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รหัสหน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   90
                  TabIndex        =   198
                  Top             =   690
                  Width           =   975
               End
               Begin VB.Label lblHT2D2Area 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รหัสเขตท้องที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   2850
                  TabIndex        =   197
                  Top             =   690
                  Width           =   975
               End
            End
            Begin VB.Frame fraHRptType2D1 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วนราชการผู้โอน"
               Height          =   1065
               Left            =   150
               TabIndex        =   192
               Top             =   210
               Width           =   5355
               Begin EMS.SmartTextBox txtHT2D1Name 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   80
                  Top             =   270
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin EMS.SmartTextBox txtHT2D1Code 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   81
                  Top             =   660
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtHT2D1Area 
                  Height          =   315
                  Left            =   3900
                  TabIndex        =   82
                  Top             =   660
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin VB.Label lblHT2D1Area 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รหัสเขตท้องที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   2850
                  TabIndex        =   195
                  Top             =   690
                  Width           =   975
               End
               Begin VB.Label lblHT2D1Code 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รหัสหน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   90
                  TabIndex        =   194
                  Top             =   690
                  Width           =   975
               End
               Begin VB.Label lblHT2D1Name 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ชื่อ"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   810
                  TabIndex        =   193
                  Top             =   330
                  Width           =   225
               End
            End
         End
         Begin VB.Frame fraHRptType4 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ข้อมูลส่วนผู้ลงนาม"
            Height          =   2655
            Left            =   150
            TabIndex        =   214
            Top             =   1740
            Width           =   5655
            Begin VB.Frame fraHRptType4D1 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ผู้อำนวยการสำนัก"
               Height          =   1155
               Left            =   150
               TabIndex        =   215
               Top             =   210
               Width           =   5355
               Begin EMS.SmartTextBox txtHT4D1ApprName1 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   76
                  Top             =   270
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin EMS.SmartTextBox txtHT4D1ApprPos1 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   77
                  Top             =   660
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin VB.Label lblHT4D1ApprPos1 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ตำแหน่ง"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   90
                  TabIndex        =   216
                  Top             =   690
                  Width           =   975
               End
               Begin VB.Label lblHT4D1ApprName1 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ชื่อ"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   810
                  TabIndex        =   217
                  Top             =   330
                  Width           =   225
               End
            End
            Begin VB.Frame fraHRptType4D2 
               BackColor       =   &H00C0FFFF&
               Caption         =   "หัวหน้าฝ่ายบัญชี"
               Height          =   1155
               Left            =   150
               TabIndex        =   218
               Top             =   1385
               Width           =   5355
               Begin EMS.SmartTextBox txtHT4D2ApprName2 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   78
                  Top             =   270
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin EMS.SmartTextBox txtHT4D2ApprPos2 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   79
                  Top             =   660
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin VB.Label lblHT4D2ApprPos2 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ตำแหน่ง"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   90
                  TabIndex        =   219
                  Top             =   690
                  Width           =   975
               End
               Begin VB.Label lblHT4D2ApprName2 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ชื่อ"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   810
                  TabIndex        =   220
                  Top             =   330
                  Width           =   225
               End
            End
         End
         Begin VB.Frame fraHRptType1 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ข้อมูลส่วนชื่อรายงาน"
            Height          =   765
            Left            =   150
            TabIndex        =   188
            Top             =   4470
            Width           =   5655
            Begin EMS.SmartTextBox txtFundCode1 
               Height          =   315
               Left            =   1260
               TabIndex        =   74
               Top             =   270
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin EMS.SmartTextBox txtFundAccCode1 
               Height          =   315
               Left            =   4050
               TabIndex        =   75
               Top             =   270
               Width           =   1215
               _ExtentX        =   2143
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   16777215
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
            Begin VB.Label lblFundCode1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสศูนย์ต้นทุน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   90
               TabIndex        =   190
               Top             =   330
               Width           =   1095
            End
            Begin VB.Label lblFundAccCode1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสบัญชีย่อย"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   3030
               TabIndex        =   189
               Top             =   330
               Width           =   945
            End
         End
         Begin VB.Frame fraHRptType3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ข้อมูลส่วนหัวรายงาน"
            Height          =   3075
            Left            =   150
            TabIndex        =   204
            Top             =   2100
            Width           =   5655
            Begin VB.CommandButton cmdReportCalen 
               Height          =   315
               Left            =   3645
               Style           =   1  'Graphical
               TabIndex        =   91
               Top             =   660
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOwnerName 
               Height          =   315
               Left            =   2460
               TabIndex        =   89
               Top             =   270
               Width           =   2805
               _ExtentX        =   4948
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
            Begin MSMask.MaskEdBox mskReportDate 
               Height          =   315
               Left            =   2460
               TabIndex        =   90
               Top             =   660
               Width           =   1140
               _ExtentX        =   2011
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin EMS.ComboSelect cboReportName 
               Height          =   315
               Left            =   2460
               TabIndex        =   92
               Top             =   1050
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
            Begin EMS.SmartTextBox txtReportPosition 
               Height          =   315
               Left            =   2460
               TabIndex        =   93
               Top             =   1440
               Width           =   2805
               _ExtentX        =   4948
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
            Begin EMS.SmartTextBox txtOrgnName 
               Height          =   315
               Left            =   2460
               TabIndex        =   94
               Top             =   1830
               Width           =   2805
               _ExtentX        =   4948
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
            Begin EMS.SmartTextBox txtSubOrgnName 
               Height          =   315
               Left            =   2460
               TabIndex        =   95
               Top             =   2220
               Width           =   2805
               _ExtentX        =   4948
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
            Begin EMS.SmartTextBox txtOrgnTelNo 
               Height          =   315
               Left            =   1260
               TabIndex        =   96
               Top             =   2610
               Width           =   1215
               _ExtentX        =   2143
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
            Begin EMS.SmartTextBox txtOrgnFaxNo 
               Height          =   315
               Left            =   4050
               TabIndex        =   97
               Top             =   2610
               Width           =   1215
               _ExtentX        =   2143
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
            Begin VB.Label lblOrgnFaxNo 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "โทรสาร"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   3300
               TabIndex        =   213
               Top             =   2670
               Width           =   675
            End
            Begin VB.Label lblOrgnTelNo 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "โทรศัพท์"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   212
               Top             =   2670
               Width           =   675
            End
            Begin VB.Label lblSubOrgnName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วน/กอง/สำนัก"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1140
               TabIndex        =   211
               Top             =   2280
               Width           =   1245
            End
            Begin VB.Label lblOrgnName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1620
               TabIndex        =   210
               Top             =   1890
               Width           =   765
            End
            Begin VB.Label lblReportPosition 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1680
               TabIndex        =   209
               Top             =   1500
               Width           =   705
            End
            Begin VB.Label lblReportName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ชื่อผู้รายงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1500
               TabIndex        =   208
               Top             =   1080
               Width           =   885
            End
            Begin VB.Label lblReportDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "วัน/เดือน/ปี ที่รายงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   206
               Top             =   690
               Width           =   1875
            End
            Begin VB.Label lblOwnerName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วนราชการ/รัฐวิสาหกิจเจ้าสังกัด"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   90
               TabIndex        =   205
               Top             =   330
               Width           =   2295
            End
         End
      End
      Begin VB.Frame franame 
         BackColor       =   &H00FFFFFF&
         Height          =   735
         Left            =   5640
         TabIndex        =   27
         Top             =   120
         Width           =   5955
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
            ForeColor       =   &H00DD5500&
            Height          =   525
            Left            =   30
            TabIndex        =   28
            Top             =   150
            Width           =   5595
         End
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6135
         Left            =   150
         TabIndex        =   102
         Top             =   300
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   10821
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
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวอย่างก่อนพิมพ์"
      Height          =   375
      Left            =   8760
      TabIndex        =   1
      Top             =   6660
      Width           =   1450
   End
   Begin VB.CommandButton cmdEnd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10230
      TabIndex        =   2
      Top             =   6660
      Width           =   1450
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1635
      Index           =   20
      Left            =   3810
      TabIndex        =   19
      Top             =   9540
      Width           =   5445
      Begin VB.ComboBox cboBudgetEquipType128 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   900
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtEqTypeCode20_From 
         Height          =   315
         Left            =   1920
         TabIndex        =   21
         Top             =   510
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtEqTypeCode20_To 
         Height          =   315
         Left            =   2970
         TabIndex        =   22
         Top             =   510
         Width           =   675
         _ExtentX        =   1191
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
      Begin VB.Label Label43 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2760
         TabIndex        =   25
         Top             =   540
         Width           =   315
      End
      Begin VB.Label Label821 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   690
         TabIndex        =   24
         Top             =   570
         Width           =   1215
      End
      Begin VB.Label Label47 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   23
         Top             =   960
         Width           =   915
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1635
      Index           =   21
      Left            =   0
      TabIndex        =   8
      Top             =   9750
      Width           =   5445
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   1890
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1890
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   390
         Width           =   315
      End
      Begin VB.ComboBox cboBudgetEquipType129 
         Height          =   315
         Left            =   1140
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   1110
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   750
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   390
         Width           =   2685
         _ExtentX        =   4736
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrgid129 
         Height          =   300
         Index           =   0
         Left            =   1170
         TabIndex        =   14
         Top             =   390
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid129 
         Height          =   300
         Index           =   1
         Left            =   1170
         TabIndex        =   15
         Top             =   750
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label44 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   810
         TabIndex        =   18
         Top             =   780
         Width           =   285
      End
      Begin VB.Label Label45 
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน "
         Height          =   195
         Left            =   330
         TabIndex        =   17
         Top             =   420
         Width           =   885
      End
      Begin VB.Label Label48 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   270
         TabIndex        =   16
         Top             =   1170
         Width           =   915
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   0
      TabIndex        =   3
      Top             =   6480
      Width           =   6135
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   5640
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Check1"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   255
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1290
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   180
         Width           =   4290
         _ExtentX        =   7567
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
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
         DisableBorderColor=   12632256
      End
      Begin VB.Label Label60 
         BackStyle       =   0  'Transparent
         Caption         =   "นำลง File"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   480
         TabIndex        =   7
         Top             =   240
         Width           =   705
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6240
      Top             =   6540
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Label Label23 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Caption         =   "ปีงบประมาณ"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   0
      TabIndex        =   137
      Top             =   0
      Width           =   975
   End
   Begin VB.Label Label102 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Caption         =   "เลขที่เช็ค"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   103
      Top             =   0
      Width           =   1095
   End
End
Attribute VB_Name = "frmACCS160"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS160"
Private Const SCREEN_ID = "ACCS160"
Private Const TITLE_NAME = "รายงานในระบบงบประมาณ"
Private Const CONST_REPORT_101 = 0
Private Const CONST_REPORT_102 = 1
Private Const CONST_REPORT_103 = 2
Private Const CONST_REPORT_104 = 3
Private Const CONST_REPORT_105 = 4
Private Const CONST_REPORT_106 = 5
Private Const CONST_REPORT_107 = 6

Private Enum REPORT_TYPE
   detail = 0
   summary
End Enum

Private rpt As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long
Private mstrBuget_type As String
Private StrService_Opt As String
Dim FlagLoad_Record As Boolean
Private mOrgID As String
Private mOrgcodeF123 As String
Private mOrgcodeF104_fr As String
Private mOrgcodeF104_to As String
Private mrecord_code() As String
Private mCurent_key_Report As String
Private mrecord_id As String
Private Type TypeRecord
    REG_TYPE_ID As String
    REG_TYPE_CODE As String
    REG_TYPE_NAME As String
End Type
Private mArRecord() As TypeRecord
Private Const mConstMachineFormat13 = "__-_____-____-__"
Private mDoh_ID As String
Private marrBookBank As CgrdArray
Dim FlagSelectRpt As Boolean
Dim mSCREEN_id As String
Dim mCon_id As String
Dim cClsOrg As clsOrg

Private mClsExpense As clsExpense

Private mFCCArray As CgrdArray
Private Enum COL
   C_FORM_TYPE_NAME = 0
   C_CONFIG_DESC
   C_CONFIG_VALUE
   C_FORM_TYPE
   C_CONFIG_NAME
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Private Sub cboReportName_Change()
On Error GoTo ErrHandle
   
   txtReportPosition.text = cboReportName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReportName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReportName_Click()
On Error GoTo ErrHandle

   txtReportPosition.text = cboReportName.Text2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReportName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHK_TRUE Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.text = gAppPathReport & mCurent_key_Report & ".csv" 'treeReport.SelectedItem.Key & ".txt"
   Else
      cmdToFile.Enabled = False
      txtToFile.Locked = True
      txtToFile.text = ""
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

'Private Sub cmdAcc_Click()
'On Error GoTo ErrHandle
'
'   Dim frm As frmACCS522
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If Not AccValidate_Lengh(txtBgYear.text, "ปีงบประมาณ", 4, 4, True) Then
'      mLock.UnlockUI
'      If txtBgYear.Visible And txtBgYear.Enabled Then
'         txtBgYear.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   Set frm = New frmACCS522
'   frm.BUDGET_YEAR = txtBgYear.text
'   frm.gSRH_FLAG = "Y"
'   Load frm
'   frm.Show vbModal
'   If Not frm.SelectCancel Then
'      txtAccCode.text = frm.gAcc_code
'      txtAccName.text = frm.gAcc_name
'      txtAccCode.tag = frm.gAcc_id
'   End If
'
'   Unload frm
'
'BEFORE_EXIT:
'   Set frm = Nothing
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdAcc_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate.Item(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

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

Private Sub cmdCalenR125_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDateR125(Index))
   If mskDateR125(Index).Visible And mskDateR125(Index).Enabled Then
      mskDateR125(Index).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalenR125_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cmdDate_Sim_Click(Index As Integer)
'On Error GoTo ErrHandle
'
' Call ClickCalendar(mskDate_Sim(Index))
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Sim_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   FlagLoad_Record = False
   Unload Me
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  '#############  validate report  ################
   If Not Validate_date_Preview Then
      GoTo BEFORE_EXIT
   End If
   

    If Not ValidateFileName(txtToFile.text) Then
       mLock.UnlockUI
       If txtToFile.Visible And txtToFile.Enabled Then
          txtToFile.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    frmPreview.mSVSP.SaveFile = True
    frmPreview.mSVSP.FileName = Trim$(txtToFile.text)
    Call frmPreview.mSVSP.OpenSaveFile

   
   '#############  Load Form Preview ################
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  Preview report  ################
    If rpt.Previews(mErrCode) Then
        If Not mErrCode = RET_DATA_NOT_FOUND Then
         Dim strName As String
         strName = "รายงานผลการใช้จ่ายเงินแยกตามค่าใช้จ่าย"
         Call GetResMsg(0, GetMsg(Export_Complete, strName), "", vbInformation, MSG_TITLE_INFORMATION)
      End If
   
   Else
      If mErrCode <> RET_OK Then
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrg(Index), txtOrgName(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch1_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCodeR101, txtOrgNameR101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch10_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCode2F101, txtOrgName2F101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch11_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCodeR102, txtOrgNameR102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch12_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCode2R102, txtOrgName2R102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch2_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCode2R101, txtOrgName2R101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch3_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCodeR103, txtOrgNameR103)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch4_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCodeR104, txtOrgNameR104)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch5_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCodeR105, txtOrgNameR105)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch6_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCode2R105, txtOrgName2R105)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch7_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCodeR106, txtOrgNameR106)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch8_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCode2R106, txtOrgName2R106)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOrgSearch9_Click()
On Error GoTo ErrHandle
   
 Call OnCmdOrgClick(mskOrgCodeF101, txtOrgNameF101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Debug.Print "cmdPreview_Click", treeReport.SelectedItem.text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(txtToFile.text) Then
         mLock.UnlockUI
         If txtToFile.Visible And txtToFile.Enabled Then
            txtToFile.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   
'#############  validate report  ################
   If Not Validate_date_Preview Then
      GoTo BEFORE_EXIT
   End If
'#############  Load Form Preview ################
   
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
'############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreview_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_date_Preview() As Boolean
Validate_date_Preview = False

Set cClsOrg = New clsOrg

Dim WhichError As Enum_ErrorType
   Select Case mCurent_key_Report '
   
      Case "ACCF101"
                  
            If Trim$(txtYearAccf101.text) = "" Then
                     Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     txtYearAccf101.SetFocus
                     GoTo BEFORE_EXIT
            End If
            
            If Len(txtYearAccf101.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccf101.Enabled Then txtYearAccf101.SetFocus
                     GoTo BEFORE_EXIT
            End If
                  
            If Trim$(txtSendNoAccf101.text) = "" Then
                     Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     txtSendNoAccf101.SetFocus
                     GoTo BEFORE_EXIT
                  End If
            
                  
            If Not Global_Validate_OrgCode_FromTo(mskOrgCodeF101, mskOrgCode2F101, txtOrgNameF101, txtOrgName2F101, False, True, "หน่วยงาน จาก", "หน่วยงาน ถึง") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
            
            If Not ValidateRptHeaderType1() Then
               GoTo BEFORE_EXIT
            End If
            
            If Not ValidateRptHeaderType4() Then
               GoTo BEFORE_EXIT
            End If
            
      Case "ACCF102"
            If Trim$(txtYearAccf102.text) = "" Then
                     Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     txtYearAccf102.SetFocus
                     GoTo BEFORE_EXIT
                  End If
           If Len(txtYearAccf102.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccf102.Enabled Then txtYearAccf102.SetFocus
                     GoTo BEFORE_EXIT
            End If
                  
            If Trim$(txtSendNoAccf102.text) = "" Then
                     Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     txtSendNoAccf102.SetFocus
                     GoTo BEFORE_EXIT
                  End If
                                    
      Case "ACCR101"
            If Not AccValidate_BudgetYear(txtYearAccr101.text, , True) Then
                mLock.UnlockUI
                If txtYearAccr101.Visible And txtYearAccr101.Enabled Then
                   txtYearAccr101.SetFocus
                End If
                GoTo BEFORE_EXIT
             End If
                           
            If Not Global_Validate_OrgCode_FromTo(mskOrgCodeR101, mskOrgCode2R101, txtOrgNameR101, txtOrgName2R101, False, True, "หน่วยงาน จาก", "หน่วยงาน ถึง") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
                  
       Case "ACCR102"
            If Trim$(txtYearAccr102.text) = "" Then
                     Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                     mLock.UnlockUI
                     txtYearAccr102.SetFocus
                     GoTo BEFORE_EXIT
                  End If
           If Len(txtYearAccr102.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccr102.Enabled Then txtYearAccr102.SetFocus
                     GoTo BEFORE_EXIT
            End If
            
            If Not Global_Validate_OrgCode_FromTo(mskOrgCodeR102, mskOrgCode2R102, txtOrgNameR102, txtOrgName2R102, False, True, "หน่วยงาน จาก", "หน่วยงาน ถึง") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
                  
       Case "ACCR103"
       
         If Not Global_Validate_OrgCode(mskOrgCodeR103, txtOrgNameR103, "หน่วยงาน", False) Then
               mLock.UnlockUI
               mskOrgCodeR103.SetFocus
               GoTo BEFORE_EXIT
         End If
       
          If Trim$(txtYearAccr103.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr103.SetFocus
                  GoTo BEFORE_EXIT
               End If
           If Len(txtYearAccr103.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccr103.Enabled Then txtYearAccr103.SetFocus
                     GoTo BEFORE_EXIT
            End If
               
           If Trim$(cboMonthAccr103.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  cboMonthAccr103.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
         Case "ACCR104"
         If Not Global_Validate_OrgCode(mskOrgCodeR104, txtOrgNameR104, "หน่วยงาน", False) Then
               mLock.UnlockUI
               mskOrgCodeR104.SetFocus
               GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtYearAccr104.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr104.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
           If Len(txtYearAccr104.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccr104.Enabled Then txtYearAccr104.SetFocus
                     GoTo BEFORE_EXIT
            End If
               
         If Trim$(cboMonthAccr104.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  cboMonthAccr104.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
         
         Case "ACCR105"
         If Trim$(txtYearAccr105.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr105.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
           If Len(txtYearAccr105.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccr105.Enabled Then txtYearAccr105.SetFocus
                     GoTo BEFORE_EXIT
            End If
               
            If mskDate(0).text = gConstMskDate Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  mskDate(0).SetFocus
                  GoTo BEFORE_EXIT
            End If
               
            If Not AccValidate_Date(mskDate(0), "วันที่", True) Then
                 mLock.UnlockUI
                 mskDate(0).SetFocus
                 GoTo BEFORE_EXIT
            End If
         
         If Not Global_Validate_OrgCode_FromTo(mskOrgCodeR105, mskOrgCode2R105, txtOrgNameR105, txtOrgName2R105, False, True, "หน่วยงาน จาก", "หน่วยงาน ถึง") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
                  
         Case "ACCR106"
         If Trim$(txtYearAccr106.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr106.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
           If Len(txtYearAccr106.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccr106.Enabled Then txtYearAccr106.SetFocus
                     GoTo BEFORE_EXIT
            End If
               
           If mskDate(1).text = gConstMskDate Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  mskDate(1).SetFocus
                  GoTo BEFORE_EXIT
               End If
               
         If Not AccValidate_Date(mskDate(1), "วันที่", True) Then
                 mLock.UnlockUI
                 mskDate(1).SetFocus
                 GoTo BEFORE_EXIT
                 End If
               
         
         If Not Global_Validate_OrgCode_FromTo(mskOrgCodeR106, mskOrgCode2R106, txtOrgNameR106, txtOrgName2R106, False, True, "หน่วยงาน จาก", "หน่วยงาน ถึง") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
            
         
       Case "ACCR107"
         If Trim$(txtYearAccr107.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr107.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
         If Len(txtYearAccr107.text) <> 4 Then
                     If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
                     mLock.UnlockUI
                     If txtYearAccr107.Enabled Then txtYearAccr107.SetFocus
                     GoTo BEFORE_EXIT
            End If
               
      Case "ACCR108"
         If Trim$(txtYearAccr108.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr108.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
      Case "ACCR109"
         If Trim$(txtYearAccr109.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr109.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
            If Trim$(cboMonthAccr109.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  cboMonthAccr109.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
      Case "ACCR110"
         If Trim$(txtYearAccr110.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr110.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
      Case "ACCR111"
         If Trim$(txtYearAccr111.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr111.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
      Case "ACCR112"
         If Trim$(txtYearAccr112.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr112.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
          If Trim$(cboMonthAccr112.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  cboMonthAccr112.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
         Case "ACCR114_121"
         If Trim$(txtYearAccr114_121.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr114_121.SetFocus
                  GoTo BEFORE_EXIT
               End If
               
         Case "ACCR122_124"
         If Trim$(txtYearAccr122_124.text) = "" Then
                  Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  txtYearAccr122_124.SetFocus
                  GoTo BEFORE_EXIT
               End If
      
         Case "ACCR125"
            If Trim$(txtBudgetYearR125.text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If txtBudgetYearR125.Visible And txtBudgetYearR125.Enabled Then
                  txtBudgetYearR125.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            
            If Trim$(mskOrgCodeR125.text) = gConstOrgAddressFormat Then
               Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If mskOrgCodeR125.Visible And mskOrgCodeR125.Enabled Then
                  mskOrgCodeR125.SetFocus
               End If
               GoTo BEFORE_EXIT
            Else
               If Not GetOrg_Acc(cClsOrg, mskOrgCodeR125) Then GoTo BEFORE_EXIT
               txtOrgNameR125.text = cClsOrg.Org_Name
            End If
            

   
            If Not AccValidate_Date_FromTo_Ex(mskDateR125(0), mskDateR125(1), "วันที่ (จาก)", "วันที่ (ถึง)", False, False, , WhichError) Then
               Select Case WhichError
                  Case ERR_TYPE_FROM
                     mLock.UnlockUI
                     If mskDateR125(0).Visible And mskDateR125(0).Enabled Then
                        mskDateR125(0).SetFocus
                     End If
                     GoTo BEFORE_EXIT
                  Case ERR_TYPE_TO
                     mLock.UnlockUI
                     If mskDateR125(1).Visible And mskDateR125(1).Enabled Then
                        mskDateR125(1).SetFocus
                     End If
                     GoTo BEFORE_EXIT
               End Select
            End If
          If mskDateR125(0).text <> gConstMskDate And mskDateR125(1).text <> gConstMskDate Then
               If GetBudgetYear(mskDateR125(0).text) <> GetBudgetYear(mskDateR125(1).text) Or GetBudgetYear(mskDateR125(0).text) <> txtBudgetYearR125.text Or GetBudgetYear(mskDateR125(1).text) <> txtBudgetYearR125.text Then
                  Call GetResMsg(0, GetMsg(Invalid_Data, "ช่วงวันที่กันเงิน", "[ต้องอยู่ในปีงบประมาณเดียวกัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  mskDateR125(0).SetFocus
                  GoTo BEFORE_EXIT
               End If
          End If

      Case "ACCR131"
            '=== ปีงบประมาณ ===
            If Not AccValidate_BudgetYear(txtBgYear.text, , True) Then
                mLock.UnlockUI
                If txtBgYear.Visible And txtBgYear.Enabled Then
                   txtBgYear.SetFocus
                End If
                GoTo BEFORE_EXIT
             End If
            
            '=== ค่าใช้จ่าย ===
            If cboExpName.text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, Label51.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboExpName.Enabled = True Then cboExpName.SetFocus
               GoTo BEFORE_EXIT
            End If
         
            '=== หน่วยงาน ===
            If Not Global_Validate_OrgCode_FromTo(mskOrg(0), mskOrg(1), txtOrgName(0), txtOrgName(1), False, True, "หน่วยงาน (จาก)", "หน่วยงาน (ถึง)") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
            
            '=== สิ้นสุด ณ วันที่ ===
            If Not AccValidate_Date(mskDate(2), "สิ้นสุด ณ วันที่", True) Then
                 mLock.UnlockUI
                 mskDate(2).SetFocus
                 GoTo BEFORE_EXIT
            End If
            
      Case "ACCR132"
            '=== ปีงบประมาณ ===
            If Not AccValidate_BudgetYear(txtBgYear.text, , True) Then
                mLock.UnlockUI
                If txtBgYear.Visible And txtBgYear.Enabled Then
                   txtBgYear.SetFocus
                End If
                GoTo BEFORE_EXIT
             End If
             
             '=== รูปแบบรายงาน ===
             If cboReportType.listindex = -1 Then
               Call GetResMsg(0, GetMsg(Missing_Data, "รูปแบบรายงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboReportType.Visible And cboReportType.Enabled Then
                  cboReportType.SetFocus
               End If
               GoTo BEFORE_EXIT
             End If
            
            '=== วันที่บันทึกข้อมูลในระบบ ===
            If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่บันทึกข้อมูลในระบบ (จาก)", "วันที่บันทึกข้อมูลในระบบ (ถึง)", True) Then
               mLock.UnlockUI
               If mskDate(2).Visible And mskDate(2).Enabled Then
                  mskDate(2).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         
            '=== หน่วยงาน ===
            If Not Global_Validate_OrgCode_FromTo(mskOrg(0), mskOrg(1), txtOrgName(0), txtOrgName(1), False, True, "หน่วยงาน (จาก)", "หน่วยงาน (ถึง)") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
         
   End Select

Validate_date_Preview = True
BEFORE_EXIT:
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Debug.Print "cmdPrint_Click", treeReport.SelectedItem.text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_date_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(txtToFile.text) Then
         mLock.UnlockUI
         If txtToFile.Visible And txtToFile.Enabled Then
            txtToFile.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
      
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  save file ################

'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
'############# show report  ################
   Set frmPrintDialog.vsPrinterObject = frmPreview.mSVSP.VSPrinterObj
   mLock.UnlockUI
   frmPrintDialog.Show vbModal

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

Private Sub cmdReportCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskReportDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskReportDate.Enabled Then mskReportDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReportCalen_Click")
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadCbo()
On Error GoTo ErrHandle

    Call LoadComboBudgetMonth(cboMonthAccr103)
    Call LoadComboBudgetMonth(cboMonthAccr104)
    Call LoadComboBudgetMonth(cboMonthAccr109)
    Call LoadComboBudgetMonth(cboMonthAccr112)
    Call LoadComboBudgetMonth(cboMonthAccr122_124)
    
    cboReportType.Clear
    cboReportType.AddItem ("แสดงข้อมูลแบบละเอียด")
    cboReportType.AddItem ("แสดงข้อมูลแบบสรุป")
    cboReportType.listindex = 0
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   Err.Raise gErrhandler.LastErrNo, "LoadCbo", gErrhandler.LastErrMsg
End Sub

Private Sub DisabledOrgCode()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me.Controls
      If TextStartWith(obj.name, "mskOrgCode") Or TextStartWith(obj.name, "cmdOrg") Then
         obj.Enabled = False
      End If
   Next obj
   
   mskOrg(0).Enabled = False
   cmdOrg(0).Enabled = False
   mskOrg(1).Enabled = False
   cmdOrg(1).Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisabledOrgCode")
   Err.Raise gErrhandler.LastErrNo, "DisabledOrgCode", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
     
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdReportCalen.Picture = LoadResPicture("CALENDAR", 0)
   
   Call InitForm_Style(Me, True, True)
   
   mSCREEN_id = SCREEN_ID & "-" & gCurrBudgetEquipType
   
   Set mFCCArray = New CgrdArray
   Call mFCCArray.init(COL.C_COUNT)
   
   cboReportName.Clone = gCboOfficer
   cboReportName.LockLevel = cbsOffice
   
   If Not gUser.IsOrgCenter Then
      DisabledOrgCode
   End If
   
   Call SetHideFra
   Select Case Trim(frmMain.lblBudEquipType.Caption)
      Case "ทั้งหมด"
      Call LoadReportIn_Buget
   End Select
   
   Call LoadFormConfigData
   Call LoadReportIn_Buget
   Call LoadCbo
   
   Set mClsExpense = New clsExpense
   
   FlagSelectRpt = False
   
   cmdPreview.Enabled = False
   cmdPrint.Enabled = False
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   
   Call SetTreePermission(SCREEN_ID, treeReport)
   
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

Public Sub SetTreePermission(ByVal ScreenID As String, treeReport As TreeView, Optional ByVal pCurrBudgetEquipType As String)
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim Permission() As Type_Permission
   
   If Not CHECK_PERMISSION Then GoTo BEFORE_EXIT
   If Len(ScreenID) = 0 Then GoTo BEFORE_EXIT
   
   If Not SEC_GetPermission(ScreenID, Permission) Then GoTo BEFORE_EXIT
 '  If Permission Is Nothing Then GoTo BEFORE_EXIT
   For i = 1 To treeReport.Nodes.count
      treeReport.Nodes.Item(i).tag = gPERMISSION_DISABLED 'Error , Not found
      For j = 1 To UBound(Permission)
         If Permission(j).ObjectCode = (treeReport.Nodes.Item(i).Key & pCurrBudgetEquipType) Then
            treeReport.Nodes.Item(i).tag = Permission(j).status 'Found
            Exit For
         End If
      Next j
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTreePermission")
   Err.Raise gErrhandler.LastErrNo, "SetTreePermission", gErrhandler.LastErrMsg
End Sub

'//** งานเงินทุน
Private Sub LoadReportIn_Buget()
On Error GoTo ErrHandle
Dim i As Integer
   
   Call SetHideFra
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "ACCS160", "รายงานในระบบงบประมาณ"
   With treeReport


      .Nodes.Add "ACCS160", tvwChild, "ACCF101", (i + 1) & ".บัญชีเงินขายบิลประจำปี"
      i = i + 1
'      .Nodes.Add "ACCS160", tvwChild, "ACCF102", (i + 1) & ".ใบแจ้งการขอโอนขายบิล"
'      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR101", (i + 1) & ".รายงานสรุปเอกสารโอนขายบิล"
      i = i + 1
'      .Nodes.Add "ACCS160", tvwChild, "ACCR102", (i + 1) & ".รายงานสรุปข้อมูลกำหนดวงเงิน"
'      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR103", (i + 1) & ".รายงานผลการใช้จ่ายเงินทุนหมุนเวียนค่าเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR104", (i + 1) & ".รายงานการผูกพันงบประมาณ"
      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR105", (i + 1) & ".รายงานสรุปข้อมูลการกันเงิน"
      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR106", (i + 1) & ".รายงานสรุปข้อมูลการหักเงิน"
      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR125", (i + 1) & ".ใบสำคัญเจ้าหนี้ (EF10)"
      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR131", (i + 1) & ".รายงานผลการใช้จ่ายเงินแยกตามค่าใช้จ่าย"
      i = i + 1
      .Nodes.Add "ACCS160", tvwChild, "ACCR132", (i + 1) & ".รายงานผลการใช้จ่ายเงินงบประมาณ (ตามวันที่บันทึกข้อมูลในระบบ)"
      i = i + 1
      
      treeReport.Nodes(1).Expanded = True
      cmdExport.Visible = False
      cmdExport.Enabled = False
      
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReportIn_Buget")
   Err.Raise gErrhandler.LastErrNo, "LoadReportIn_Buget", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmACCS160 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub SetHideFra()
On Error GoTo ErrHandle
Dim i As Integer
   
   fraCondition.Visible = False
   franame.Visible = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHideFra")
   Err.Raise gErrhandler.LastErrNo, "SetHideFra", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   
   Dim ctrl As control

   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function TextStartWith(pSource As String, pData As String) As Boolean
On Error GoTo ErrHandle

   If Mid(pSource, 1, Len(pData)) = pData Then
      TextStartWith = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TextStartWith")
   Err.Raise gErrhandler.LastErrNo, "TextStartWith", gErrhandler.LastErrMsg
End Function

Private Function TextEndWith(pSource As String, pData As String) As Boolean
On Error GoTo ErrHandle

   If Mid(pSource, Len(pSource) - Len(pData), Len(pSource)) = pData Then
      TextEndWith = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TextEndWith")
   Err.Raise gErrhandler.LastErrNo, "TextEndWith", gErrhandler.LastErrMsg
End Function

Private Sub TreenReportClick()
On Error GoTo ErrHandle
Dim tabIndex As Integer

   'ซ่อน
   Call SetHideFra
   
   mCurent_key_Report = treeReport.SelectedItem.Key
   
   chkToFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPreview.Visible = True
   cmdPrint.Visible = True
   cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdExport.Visible = False
   cmdExport.Enabled = False
   
   fraACCF101.Visible = False
   fraACCF102.Visible = False
   fraACCR101.Visible = False
   fraACCR102.Visible = False
   fraACCR103.Visible = False
   fraACCR104.Visible = False
   fraACCR105.Visible = False
   fraACCR106.Visible = False
   fraACCR107.Visible = False
   fraACCR108.Visible = False
   fraACCR109.Visible = False
   fraACCR110.Visible = False
   fraACCR111.Visible = False
   fraACCR112.Visible = False
   fraACCR114_121.Visible = False
   fraACCR122_124.Visible = False
   fraACCR125.Visible = False
   fraACCR131.Visible = False
   
   fraHRptType1.Visible = False
   fraHRptType2.Visible = False
   fraHRptType3.Visible = False
   fraHRptType4.Visible = False
          
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
      Case "ACCF101"
         Call DefaultHeaderReportType1
         Call DefaultHeaderReportType4
         
         fraCondition.Visible = True
         fraACCF101.Visible = True
         fraHRptType1.Visible = True
         fraHRptType4.Visible = True
         Call SetPostion(fraACCF101)
         Call SetFramePos(fraHRptType1, fraACCF101)
         Call SetFramePos(fraHRptType4, fraHRptType1)
         mLock.UnlockUI
         mskOrgCodeF101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeF101.tag = gUser.ORG_ID
         txtOrgNameF101.text = gUser.Org_Name
         mskOrgCode2F101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2F101.tag = gUser.ORG_ID
         txtOrgName2F101.text = gUser.Org_Name
         Call SetSmartTextBoxProperty(txtOrgNameF101, tabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName2F101, tabIndex, True)
         txtYearAccf101.text = gUser.Default_Budget_Year
         txtYearAccf101.SetFocus
         
       Case "ACCF102"
         fraCondition.Visible = True
         fraACCF102.Visible = True
         Call SetPostion(fraACCF102)
         mLock.UnlockUI
         txtYearAccf102.text = gUser.Default_Budget_Year
         txtYearAccf102.SetFocus
         
      Case "ACCR101"
         fraCondition.Visible = True
         fraACCR101.Visible = True
         Call SetPostion(fraACCR101)
         mLock.UnlockUI
         mskOrgCodeR101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR101.tag = gUser.ORG_ID
         txtOrgNameR101.text = gUser.Org_Name
         mskOrgCode2R101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R101.tag = gUser.ORG_ID
         txtOrgName2R101.text = gUser.Org_Name
         Call SetSmartTextBoxProperty(txtOrgNameR101, tabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName2R101, tabIndex, True)
         txtYearAccr101.text = gUser.Default_Budget_Year
         txtYearAccr101.SetFocus
      
      Case "ACCR102"
         fraCondition.Visible = True
         fraACCR102.Visible = True
         Call SetPostion(fraACCR102)
         mLock.UnlockUI
         mskOrgCodeR102.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR102.tag = gUser.ORG_ID
         txtOrgNameR102.text = gUser.Org_Name
         mskOrgCode2R102.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R102.tag = gUser.ORG_ID
         txtOrgName2R102.text = gUser.Org_Name
         Call SetSmartTextBoxProperty(txtOrgNameR102, tabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName2R102, tabIndex, True)
         txtYearAccr102.text = gUser.Default_Budget_Year
         txtYearAccr102.SetFocus
     
      Case "ACCR103"
         fraCondition.Visible = True
         fraACCR103.Visible = True
         Call SetPostion(fraACCR103)
         mLock.UnlockUI
         mskOrgCodeR103.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR103.tag = gUser.ORG_ID
         txtOrgNameR103.text = gUser.Org_Name
         txtYearAccr103.text = gUser.Default_Budget_Year
         Call SetSmartTextBoxProperty(txtOrgNameR103, tabIndex, True)
         
         If mskOrgCodeR103.Visible And mskOrgCodeR103.Enabled Then
            mskOrgCodeR103.SetFocus
         Else
            If txtYearAccr103.Visible And txtYearAccr103.Enabled Then
               txtYearAccr103.SetFocus
            End If
         End If
         
      Case "ACCR104"
         fraCondition.Visible = True
         fraACCR104.Visible = True
         Call SetPostion(fraACCR104)
         mLock.UnlockUI
         mskOrgCodeR104.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR104.tag = gUser.ORG_ID
         txtOrgNameR104.text = gUser.Org_Name
         txtYearAccr104.text = gUser.Default_Budget_Year
         
         Call SetSmartTextBoxProperty(txtOrgNameR104, tabIndex, True)
         
         If mskOrgCodeR104.Visible And mskOrgCodeR104.Enabled Then
            mskOrgCodeR104.SetFocus
         Else
            If txtYearAccr104.Visible And txtYearAccr104.Enabled Then
               txtYearAccr104.SetFocus
            End If
         End If
         
      Case "ACCR105"
         fraCondition.Visible = True
         fraACCR105.Visible = True
         Call SetPostion(fraACCR105)
         mLock.UnlockUI
         mskOrgCodeR105.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR105.tag = gUser.ORG_ID
         txtOrgNameR105.text = gUser.Org_Name
         mskOrgCode2R105.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R105.tag = gUser.ORG_ID
         txtOrgName2R105.text = gUser.Org_Name
         txtYearAccr105.text = gUser.Default_Budget_Year
         Call SetSmartTextBoxProperty(txtOrgNameR105, tabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName2R105, tabIndex, True)
         txtYearAccr105.SetFocus
      
      
      Case "ACCR106"
         fraCondition.Visible = True
         fraACCR106.Visible = True
         Call SetPostion(fraACCR106)
         mLock.UnlockUI
         mskOrgCodeR106.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR106.tag = gUser.ORG_ID
         txtOrgNameR106.text = gUser.Org_Name
         mskOrgCode2R106.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R106.tag = gUser.ORG_ID
         txtOrgName2R106.text = gUser.Org_Name
         txtYearAccr106.text = gUser.Default_Budget_Year
         Call SetSmartTextBoxProperty(txtOrgNameR106, tabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName2R106, tabIndex, True)
         txtYearAccr106.SetFocus
         
      Case "ACCR107"
         fraCondition.Visible = True
         fraACCR107.Visible = True
         Call SetPostion(fraACCR107)
         mLock.UnlockUI
         txtYearAccr107.SetFocus
         
      Case "ACCR108"
         fraCondition.Visible = True
         fraACCR108.Visible = True
         Call SetPostion(fraACCR108)
         mLock.UnlockUI
         txtYearAccr108.SetFocus
         
      Case "ACCR109"
         fraCondition.Visible = True
         fraACCR109.Visible = True
         Call SetPostion(fraACCR109)
         mLock.UnlockUI
         txtYearAccr109.SetFocus
         
         
      Case "ACCR110"
         fraCondition.Visible = True
         fraACCR110.Visible = True
         Call SetPostion(fraACCR110)
         mLock.UnlockUI
         txtYearAccr110.SetFocus
         
      Case "ACCR111"
         fraCondition.Visible = True
         fraACCR111.Visible = True
         Call SetPostion(fraACCR111)
         mLock.UnlockUI
         txtYearAccr111.SetFocus
         
      Case "ACCR112"
         fraCondition.Visible = True
         fraACCR112.Visible = True
         Call SetPostion(fraACCR112)
         mLock.UnlockUI
         txtYearAccr112.SetFocus
         
      Case "ACCR114_121"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
      Case "ACCR122_124"
         fraCondition.Visible = True
         fraACCR122_124.Visible = True
         Call SetPostion(fraACCR122_124)
         mLock.UnlockUI
         txtYearAccr122_124.SetFocus
         
      Case "ACCR125"
         fraCondition.Visible = True
         Call SetPostion(fraACCR125)
         fraACCR125.Visible = True
         
         Call SetSmartTextBoxProperty(txtBudgetYearR125, tabIndex, , eNumberOnly, gMaxLengthBudgetYear)
         Call SetMskEdBoxProperty(mskOrgCodeR125, tabIndex, gConstOrgAddressMask)
         Call SetCtrlProperty(cmdOrgSrhR125, tabIndex)
         Call SetSmartTextBoxProperty(txtOrgNameR125, tabIndex, True)
         Call SetMskEdBoxProperty(mskDateR125(0), tabIndex, gConstMskDateFormat)
         Call SetCtrlProperty(cmdCalenR125(0), tabIndex)
         Call SetMskEdBoxProperty(mskDateR125(1), tabIndex, gConstMskDateFormat)
         Call SetCtrlProperty(cmdCalenR125(1), tabIndex)
         
         txtBudgetYearR125.text = gUser.Default_Budget_Year
         mskOrgCodeR125.text = Format_OrgAddress(gUser.ORG_FULLCODE)
         txtOrgNameR125.text = gUser.Org_Name
         
         mLock.UnlockUI
         txtBudgetYearR125.SetFocus
         
     Case "ACCR131"
         fraCondition.Visible = True
         fraACCR131.Visible = True
         Call SetPostion(fraACCR131)
         mLock.UnlockUI
         
         Label42.Caption = "สิ้นสุด ณ วันที่"
         Label42.Left = 210
         mskDate(2).Left = 1260
         cmdCalen(2).Left = 2420
         Label50.Visible = False
         mskDate(3).Visible = False
         cmdCalen(3).Visible = False
         Label51.ForeColor = &HFF0000
         Label52.Visible = False
         cboReportType.Visible = False
         
         mskOrg(0).text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(0).tag = gUser.ORG_ID
         txtOrgName(0).text = gUser.Org_Name
         mskOrg(1).text = gConstOrgFormat
         mskOrg(1).tag = ""
         txtOrgName(1).text = ""
         Call SetSmartTextBoxProperty(txtOrgName(0), tabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName(1), tabIndex, True)
         txtBgYear.text = gUser.Default_Budget_Year
         txtBgYear.SetFocus
         cmdPrint.Visible = False
         cmdPrint.Enabled = False
         cmdPreview.Visible = False
         cmdPreview.Enabled = False
         cmdExport.Visible = True
         cmdExport.Enabled = cBoolTag(treeReport.SelectedItem.tag)
               
      Case "ACCR132"
         fraCondition.Visible = True
         fraACCR131.Visible = True
         Call SetPostion(fraACCR131)
         mLock.UnlockUI
         
         Label42.Caption = "วันที่บันทึกข้อมูลในระบบ"
         Label42.Left = 140
         mskDate(2).Left = 1940
         cmdCalen(2).Left = 3100
         Label50.Visible = True
         mskDate(3).Visible = True
         cmdCalen(3).Visible = True
         Label51.ForeColor = &H0
         Label52.Visible = True
         cboReportType.Visible = True
                  
         mskOrg(0).text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(0).tag = gUser.ORG_ID
         txtOrgName(0).text = gUser.Org_Name
         mskOrg(1).text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(1).tag = gUser.ORG_ID
         txtOrgName(1).text = gUser.Org_Name
         Call SetSmartTextBoxProperty(txtOrgName(0), tabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName(1), tabIndex, True)
         txtBgYear.text = gUser.Default_Budget_Year
         txtBgYear.SetFocus
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExport.Visible = False
         cmdExport.Enabled = False
         
      Case Else
         mLock.UnlockUI
         chkToFile.value = CHK_FALSE
         mLock.LockUI
         chkToFile.Enabled = False
         cmdToFile.Enabled = False
         cmdPreview.Enabled = False
         cmdPrint.Enabled = False
         txtToFile.text = ""
         
      End Select
      
      Call SetCtrlProperty(chkToFile, tabIndex)
      Call SetCtrlProperty(cmdToFile, tabIndex)
      Call SetCtrlProperty(cmdPrint, tabIndex)
      Call SetCtrlProperty(cmdPreview, tabIndex)
      Call SetCtrlProperty(cmdEnd, tabIndex)

   If fraCondition.Visible = True Then
      FlagSelectRpt = True
      chkToFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
      chkToFile.value = CHK_FALSE
      txtToFile.text = ""
   End If

   lblReport.Caption = treeReport.SelectedItem.text & Space(1) & "(" & mCurent_key_Report & ")" 'treeReport.SelectedItem.Key & ")"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreenReportClick")
   Err.Raise gErrhandler.LastErrNo, "TreenReportClick", gErrhandler.LastErrMsg
End Sub

Private Function ProcessReport() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim ORG_ID As Long
   Dim Accr103month As String
   Dim Accr104month As String
   Dim Accr109month As String
   Dim Accr112month As String
   Dim Accr122_124month As String

   ProcessReport = False
   Load frmPreview

   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
      
      Case "ACCF101"
         Set rpt = New clsRptACCF101
         Call rpt.AddParam(Unformat_Org(mskOrgCodeF101.text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrgCode2F101.text), "ORG_CODE_TO")
         Call rpt.AddParam(txtYearAccf101.text, "BUDGET_YEAR")
         Call rpt.AddParam(txtSendNoAccf101.text, "SEND_NO")
         Call rpt.AddParam("", "COND_TYPE")
         
         Call AddRptParamHeaderType1(rpt)
         Call AddRptParamHeaderType4(rpt)
         
      Case "ACCF102"
         Set rpt = New clsRptACCF102
         Call rpt.AddParam(txtYearAccf102.text, "BUDGET_YEAR")
         Call rpt.AddParam(txtSendNoAccf102.text, "SEND_NO")
         
      Case "ACCR101"
         Set rpt = New clsRptACCR101
         Call rpt.AddParam(Unformat_Org(mskOrgCodeR101.text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrgCode2R101.text), "ORG_CODE_TO")
         Call rpt.AddParam(txtYearAccr101.text, "BUDGET_YEAR")
         Call rpt.AddParam(txtSendNoAccr101.text, "SEND_NO")
         
      Case "ACCR102"
         Set rpt = New clsRptACCR102
         Call rpt.AddParam(Unformat_Org(mskOrgCodeR102.text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrgCode2R102.text), "ORG_CODE_TO")
         Call rpt.AddParam(txtYearAccr102.text, "BUDGET_YEAR")
         If chkOptionAccr102.value Then Call rpt.AddParam("2", "SRH_OPTION") Else Call rpt.AddParam("1", "SRH_OPTION")
         
         
      Case "ACCR103"
         Set rpt = New clsRptACCR103
         Call rpt.AddParam(mskOrgCodeR103.tag, "ORG_ID")
         Call rpt.AddParam(Unformat_Org(mskOrgCodeR103.text), "ORG_CODE")
         Call rpt.AddParam(txtYearAccr103.text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cboMonthAccr103, Accr103month)
         Call rpt.AddParam(Accr103month, "BUDGET_MONTH")
         Call rpt.AddParam("", "COND_TYPE")
         
      Case "ACCR104"
         Set rpt = New clsRptACCR104
         Call rpt.AddParam(mskOrgCodeR104.tag, "ORG_ID")
         Call rpt.AddParam(Unformat_Org(mskOrgCodeR104.text), "ORG_CODE")
         Call rpt.AddParam(txtYearAccr104.text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cboMonthAccr104, Accr104month)
         Call rpt.AddParam(Accr104month, "BUDGET_MONTH")
         Call rpt.AddParam("", "COND_TYPE")
         
      Case "ACCR105"
         Set rpt = New clsRptACCR105
         Call rpt.AddParam(Unformat_Org(mskOrgCodeR105.text), "ORG_FULLCODE_FROM")
         Call rpt.AddParam(Unformat_Org(mskOrgCode2R105.text), "ORG_FULLCODE_TO")
         Call rpt.AddParam(txtYearAccr105.text, "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(0).text, "DOC_DATE")
         
      Case "ACCR106"
         Set rpt = New clsRptACCR106
         Call rpt.AddParam(Unformat_Org(mskOrgCodeR106.text), "ORG_FULLCODE_FROM")
         Call rpt.AddParam(Unformat_Org(mskOrgCode2R106.text), "ORG_FULLCODE_TO")
         Call rpt.AddParam(txtYearAccr106.text, "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(1).text, "DOC_DATE")
         
      Case "ACCR107"
         Set rpt = New clsRptACCR107
         Call rpt.AddParam(txtYearAccr107.text, "BUDGET_YEAR")
         
      Case "ACCR108"
         Set rpt = New clsRptACCR108
         Call rpt.AddParam(txtYearAccr108.text, "BUDGET_YEAR")
         
      Case "ACCR109"
         Set rpt = New clsRptACCR109
         Call rpt.AddParam(txtYearAccr109.text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cboMonthAccr109, Accr109month)
         Call rpt.AddParam(Accr109month, "BUDGET_MONTH")
         
      Case "ACCR110"
         Set rpt = New clsRptACCR110
         Call rpt.AddParam(txtYearAccr110.text, "BUDGET_YEAR")
         
      Case "ACCR111"
         Set rpt = New clsRptACCR111
         Call rpt.AddParam(txtYearAccr111.text, "BUDGET_YEAR")
         
      Case "ACCR112"
         Set rpt = New clsRptACCR112
         Call rpt.AddParam(txtYearAccr112.text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cboMonthAccr112, Accr112month)
         Call rpt.AddParam(Accr112month, "BUDGET_MONTH")
         
      Case "ACCR114_121"
         Set rpt = New clsRptACCR114_121
         Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
         
      Case "ACCR122_124"
         Set rpt = New clsRptACCR122_124
         Call rpt.AddParam(txtYearAccr122_124.text, "BUDGET_YEAR")
         Call GetIndexOfCboBudgetMonth(cboMonthAccr122_124, Accr122_124month)
         Call rpt.AddParam(Accr122_124month, "BUDGET_MONTH")
         
      Case "ACCR125"
         Set rpt = New clsRptACCR125
         Call rpt.AddParam(txtBudgetYearR125.text, "BUDGET_YEAR")
         Call rpt.AddParam(cClsOrg.ORG_ID, "ORG_ID")
         Call rpt.AddParam(DateDMY2YMD(mskDateR125(0).text), "DATE_FROM")
         Call rpt.AddParam(DateDMY2YMD(mskDateR125(1).text), "DATE_TO")
         Call rpt.AddParam("125", "SERVICE")

      Case "ACCR131"
         Set rpt = New clsRptACCR131
         Call rpt.AddParam(Trim$(txtBgYear.text), "BUDGET_YEAR")
         Call rpt.AddParam(mClsExpense.EXP_ID(cboExpName.listindex), "EXP_ID")
         Call rpt.AddParam(mClsExpense.EXP_CODE(cboExpName.listindex), "EXP_CODE")
         Call rpt.AddParam(mClsExpense.EXP_NAME(cboExpName.listindex), "EXP_NAME")
         Call rpt.AddParam(Unformat_Org(mskOrg(0).text), "ORG_CODE_FR")
         Call rpt.AddParam(txtOrgName(0).text, "ORG_NAME_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(1).text), "ORG_CODE_TO")
         Call rpt.AddParam(DateDMY2YMD(mskDate(2).text), "MAX_DATE")

      Case "ACCR132"
         Select Case cboReportType.listindex
            Case REPORT_TYPE.detail
               Set rpt = New clsRptACCR132D
            Case REPORT_TYPE.summary
               Set rpt = New clsRptACCR132S
         End Select
         
         Call rpt.AddParam(Trim$(txtBgYear.text), "BUDGET_YEAR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(2).text), "CREATE_DATE_FR")
         Call rpt.AddParam(DateDMY2YMD(mskDate(3).text), "CREATE_DATE_TO")
         Call rpt.AddParam(mClsExpense.EXP_ID(cboExpName.listindex), "EXP_ID")
         Call rpt.AddParam(Unformat_Org(mskOrg(0).text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(1).text), "ORG_CODE_TO")
         
         
   End Select

   ProcessReport = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

'--------------------------------- R125 Zone ---------------------------------

Private Sub cmdOrgSrhR125_Click()
On Error GoTo ErrHandle
   
   If Not OnCmdOrgClick(mskOrgCodeR125, txtOrgNameR125, cClsOrg) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSrhR125_Click")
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

Private Sub mskDateR125_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDateR125(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateR125_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   mskOrg(Index).tag = ""
   txtOrgName(Index).text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If mskOrg(Index).text = gConstOrgAddressFormat Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(cClsOrg, mskOrg(Index)) Then
      mskOrg(Index).text = gConstOrgAddressFormat
      txtOrgName(Index).text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName(Index).text = cClsOrg.Org_Name

BEFORE_EXIT:
   Set cClsOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskOrg(Index).Visible And mskOrg(Index).Enabled Then
      mskOrg(Index).SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2F101_Change()
On Error GoTo ErrHandle

   txtOrgName2F101.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeF101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2F101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode2F101)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2F101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2F101_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If mskOrgCode2F101.text = gConstOrgAddressFormat Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(cClsOrg, mskOrgCode2F101) Then
      mskOrgCode2F101.text = gConstOrgAddressFormat
      txtOrgName2F101.text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgName2F101.text = cClsOrg.Org_Name

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2F101_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode2R101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R102_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode2R102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R102_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R105_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode2R105)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R105_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R106_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode2R106)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R106_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeF101_Change()
On Error GoTo ErrHandle

   txtOrgNameF101.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeF101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeF101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeF101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeF101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeF101_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If mskOrgCodeF101.text = gConstOrgAddressFormat Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(cClsOrg, mskOrgCodeF101) Then
      mskOrgCodeF101.text = gConstOrgAddressFormat
      txtOrgNameF101.text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgNameF101.text = cClsOrg.Org_Name

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeF101_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeR101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR102_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeR102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR102_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR103_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeR103)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR103_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR104_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeR104)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR104_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR105_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeR105)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR105_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR106_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeR106)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR106_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR125_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCodeR125)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR125_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR125_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If mskOrgCodeR125.text = gConstOrgAddressFormat Then GoTo BEFORE_EXIT

   If Not GetOrg_Acc(cClsOrg, mskOrgCodeR125) Then
      mskOrgCodeR125.text = gConstOrgAddressFormat
      txtOrgNameR125.text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtOrgNameR125.text = cClsOrg.Org_Name

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR125_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR125_Change()
On Error GoTo ErrHandle

   txtOrgNameR125.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR125_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function Validate_Year(pData As String) As Boolean
On Error GoTo ErrHandle

   Validate_Year = False

   If Not IsNumeric(pData) Or Len(pData) <> 4 Or val(pData) < 2400 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปี", " [YYYY ไม่น้อยกว่า 2400]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   Validate_Year = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Year")
   Err.Raise gErrhandler.LastErrNo, "Validate_Year", gErrhandler.LastErrMsg
End Function


Private Sub mskOrgCodeR101_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgNameR101.text = ""
   mskOrgCodeR101.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR101_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCodeR101) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgNameR101.text = cls.Org_Name
   mskOrgCodeR101.tag = gUser.ORG_ID
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR101_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR102_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgNameR102.text = ""
   mskOrgCodeR102.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR102_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR102_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCodeR102) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgNameR102.text = cls.Org_Name
  
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR102_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR103_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgNameR103.text = ""
   mskOrgCodeR103.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR103_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR103_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCodeR103) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgNameR103.text = cls.Org_Name

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR103_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR104_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgNameR104.text = ""
   mskOrgCodeR104.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR104_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR104_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, mskOrgCodeR104) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgNameR104.text = cls.Org_Name
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR104_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub ADDTAX_DATE_REPORT(sForm As Form, Optional Index As Integer)
On Error GoTo ErrHandle
Dim i As Integer

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With sForm.cboTax_Date(Index)
      .Clear
      For i = 1 To 12
         .AddItem LongMonthTH(i)
      Next

   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ADDTAX_DATE_REPORT")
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
   Call ClearField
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

'Private Sub txtAccCode_Change()
'On Error GoTo ErrHandle
'
'   txtAccCode.tag = ""
'   txtAccName.text = ""
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtAccCode_GotFocus()
'On Error GoTo ErrHandle
'
'   Call SetHighLightTextBox(txtAccCode)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtAccCode_KeyPress(KeyAscii As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Dim sAccId As String
'   Dim sAccCode As String
'   Dim sAccName As String
'
'   If KeyAscii <> vbKeyReturn Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If txtAccCode.text = "" Then
'      MsgBox GetMsg(Missing_Data, "รหัสบัญชี"), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      If txtAccCode.Visible And txtAccCode.Enabled Then
'         txtAccCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not AccValidate_Lengh(txtBgYear.text, "ปีงบประมาณ", 4, 4, True) Then
'      mLock.UnlockUI
'      If txtBgYear.Visible And txtBgYear.Enabled Then
'         txtBgYear.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not GetAccountLookup(txtBgYear.text, txtAccCode.text, sAccId, sAccCode, sAccName, , "Y") Then
'      GoTo BEFORE_EXIT
'   End If
'
'   txtAccCode.tag = sAccId
'   txtAccName.text = sAccName
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_KeyPress")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtBgYear_Change()
On Error GoTo ErrHandle

   cboExpName.Clear
   If Len(Trim$(txtBgYear.text)) = 4 Then
       Set mClsExpense = New clsExpense
       Call mClsExpense.init("", txtBgYear.text, Exp_All)
       Call mClsExpense.LoadData_CboExpenseName(cboExpName, True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYearR125_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtBudgetYearR125)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYearR125_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode20_From_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqTypeCode20_From)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode20_From_Click")
   Err.Raise gErrhandler.LastErrNo, "txtEqTypeCode20_From_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtEqTypeCode20_To_Click()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqTypeCode20_To)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode20_To_Click")
   Err.Raise gErrhandler.LastErrNo, "txtEqTypeCode20_To_Click", gErrhandler.LastErrMsg
End Sub

Private Sub init_cboBudgetEquipType(ByVal cbo As ComboBox)
On Error GoTo ErrHandle
   cbo.Clear
   cbo.AddItem "งานเงินทุนหมุนเวียน"
   cbo.AddItem "งานนอกเงินทุนหมุนเวียน"
   cbo.AddItem "ทั้งหมด"
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function get_cboBudgetEquipType(ByVal cbo As ComboBox) As String
On Error GoTo ErrHandle

   Select Case cbo.listindex
      Case 0: get_cboBudgetEquipType = gBudgetEquipType.NonGov_Code
      Case 1: get_cboBudgetEquipType = gBudgetEquipType.Gov_Code
      Case 2: get_cboBudgetEquipType = ""
   End Select
   
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "get_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function get_cboBudgetEquipTypeDesc(ByVal cbo As ComboBox) As String
On Error GoTo ErrHandle

   Select Case cbo.listindex
      Case 0: get_cboBudgetEquipTypeDesc = gBudgetEquipType.NonGov_Desc
      Case 1: get_cboBudgetEquipTypeDesc = gBudgetEquipType.Gov_Desc
      Case 2: get_cboBudgetEquipTypeDesc = "ทั้งหมด"
   End Select
   Exit Function
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "get_cboBudgetEquipTypeDesc")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub set_cboBudgetEquipType(ByVal cbo As ComboBox, ByVal BudgetEquipType As String)
On Error GoTo ErrHandle

   Select Case BudgetEquipType
      Case "F"
         cbo.listindex = 0
      Case "B"
         cbo.listindex = 1
      Case Else
         cbo.listindex = 2
   End Select
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "set_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function validate_cboBudgetEquipType(ByVal cbo As ComboBox, ByVal isRequired As Boolean) As Boolean
On Error GoTo ErrHandle
   If isRequired Then
      If cbo.listindex < 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ประเภทเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         validate_cboBudgetEquipType = False
         Exit Function
      End If
   End If
   validate_cboBudgetEquipType = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validate_cboBudgetEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskOrgCode2R101_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName2R101.text = ""
   mskOrgCode2R101.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R101_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCode2R101) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgName2R101.text = cls.Org_Name
  
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R101_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R106_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName2R106.text = ""
   mskOrgCode2R106.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R106_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R106_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCode2R106) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgName2R106.text = cls.Org_Name
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R106_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR106_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgNameR106.text = ""
   mskOrgCodeR106.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR106_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR106_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCodeR106) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgNameR106.text = cls.Org_Name
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR106_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R105_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName2R105.text = ""
   mskOrgCode2R105.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R105_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R105_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCode2R105) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgName2R105.text = cls.Org_Name
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R105_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR105_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgNameR105.text = ""
   mskOrgCodeR105.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR105_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeR105_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCodeR105) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgNameR105.text = cls.Org_Name

   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeR105_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R102_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName2R102.text = ""
   mskOrgCode2R102.tag = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R102_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode2R102_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, mskOrgCode2R102) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgName2R102.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode2R102_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPostion(frme As VB.Frame)
On Error GoTo ErrHandle
  frme.Top = 200
  frme.Left = 150
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPostion")
   Err.Raise gErrhandler.LastErrNo, "SetPostion", gErrhandler.LastErrMsg
End Sub

Private Sub SetFramePos(fraSecond As VB.Frame, Optional ByVal fraFirst As VB.Frame = Nothing, Optional ByVal gapSize As Long = 20, Optional ByVal posTopDefault As Long = 0, Optional ByVal posLeftDefault As Long = 0)
On Error GoTo ErrHandle
   If fraFirst Is Nothing Then
      fraSecond.Left = posLeftDefault
      fraSecond.Top = posTopDefault
   Else
      fraSecond.Left = fraFirst.Left
      fraSecond.Top = fraFirst.Top + fraFirst.Height + gapSize
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetContinueFramePos")
   Err.Raise gErrhandler.LastErrNo, "SetContinueFramePos", gErrhandler.LastErrMsg
End Sub

Private Sub txtSendNoAccf101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSendNoAccf101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSendNoAccf101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSendNoAccf102_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSendNoAccf102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSendNoAccf102_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSendNoAccr101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSendNoAccr101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSendNoAccr101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccf101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccf101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccf101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccf102_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccf102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccf102_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr101_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr101_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr102_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYearAccr102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr102_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr103_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr103)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr103_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr104_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr104)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr104_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr105_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYearAccr105)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr105_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr106_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr106)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr106_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr107_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYearAccr107)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr107_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr108_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYearAccr108)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr108_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr109_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr109)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr109_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr110_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr110)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr110_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr111_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr111)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr111_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr112_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr112)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr112_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr114_121_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr114_121)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr114_121_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr122_124_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccr122_124)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr122_124_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadFormConfigData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   LoadFormConfigData = False

   mFCCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstFormConfig", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
      
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_CONFIG_DESC, "CONFIG_DESC")
   Call cls.SetValue(COL.C_CONFIG_VALUE, "CONFIG_VALUE")
   Call cls.SetValue(COL.C_FORM_TYPE, "FORM_TYPE")
   Call cls.SetValue(COL.C_CONFIG_NAME, "CONFIG_NAME")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
     

   For i = 1 To Rowcount
      pData(COL.C_CONFIG_DESC) = cls.GetValue(COL.C_CONFIG_DESC)
      pData(COL.C_CONFIG_VALUE) = cls.GetValue(COL.C_CONFIG_VALUE)
      pData(COL.C_FORM_TYPE) = cls.GetValue(COL.C_FORM_TYPE)
      pData(COL.C_CONFIG_NAME) = cls.GetValue(COL.C_CONFIG_NAME)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      
      Select Case pData(COL.C_FORM_TYPE)
         Case FORM_TYPE_01
            pData(COL.C_FORM_TYPE_NAME) = FORM_TYPE_01_NAME
         Case FORM_TYPE_02
            pData(COL.C_FORM_TYPE_NAME) = FORM_TYPE_02_NAME
      End Select
      
      mFCCArray.Add pData
   Next i
      
   LoadFormConfigData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadFormConfigData")
   Err.Raise gErrhandler.LastErrNo, "LoadFormConfigData", gErrhandler.LastErrMsg
End Function

Private Function GetFormConfigValue(ByVal pConfigName As String) As String
On Error GoTo ErrHandle

   GetFormConfigValue = ""
   If Not mFCCArray Is Nothing Then
      If mFCCArray.ItemCount > 0 Then
         GetFormConfigValue = mFCCArray.data(mFCCArray.FindPattern(COL.C_CONFIG_NAME, pConfigName), COL.C_CONFIG_VALUE)
      End If
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetFormConfigValue")
   Err.Raise gErrhandler.LastErrNo, "GetFormConfigValue", gErrhandler.LastErrMsg
End Function

Private Sub AddRptParamHeaderType1(ByRef pRpt As clsReport)
On Error GoTo ErrHandle

   If Not pRpt Is Nothing Then
      Call pRpt.AddParam(txtFundCode1.text, FC_RPT_NAME_FUND_CODE)
      Call pRpt.AddParam(txtFundAccCode1.text, FC_RPT_NAME_ACCOUNT_SUBCODE)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddRptParamHeaderType1")
   Err.Raise gErrhandler.LastErrNo, "AddRptParamHeaderType1", gErrhandler.LastErrMsg
End Sub

Private Sub AddRptParamHeaderType2(ByRef pRpt As clsReport)
On Error GoTo ErrHandle

   If Not pRpt Is Nothing Then
      Call pRpt.AddParam(txtHT2D1Name.text, FC_TRANSFER_NAME)
      Call pRpt.AddParam(txtHT2D1Code.text, FC_TRANSFER_CODE)
      Call pRpt.AddParam(txtHT2D1Area.text, FC_TRANSFER_AREA)
      
      Call pRpt.AddParam(txtHT2D2Name.text, FC_OWNER_NAME)
      Call pRpt.AddParam(txtHT2D2Code.text, FC_OWNER_CODE)
      Call pRpt.AddParam(txtHT2D2Area.text, FC_OWNER_AREA)
      
      Call pRpt.AddParam(txtHT2D3Name.text, FC_ACCOUNT_NAME)
      Call pRpt.AddParam(txtHT2D3Code.text, FC_ACCOUNT_CODE)
      Call pRpt.AddParam(txtHT2D3Area.text, FC_ACCOUNT_SUBCODE)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddRptParamHeaderType2")
   Err.Raise gErrhandler.LastErrNo, "AddRptParamHeaderType2", gErrhandler.LastErrMsg
End Sub

Private Sub AddRptParamHeaderType3(ByRef pRpt As clsReport)
On Error GoTo ErrHandle
   If Not pRpt Is Nothing Then
      Call pRpt.AddParam(txtOwnerName.text, FC_REPORT_OWNER_NAME)
      Call pRpt.AddParam(DateDMY2YMD(mskReportDate.text), FC_REPORT_DATE)
      Call pRpt.AddParam(cboReportName.text, FC_REPORTER_NAME)
      Call pRpt.AddParam(txtReportPosition.text, FC_REPORTER_POS)
      Call pRpt.AddParam(txtOrgnName.text, FC_REPORTER_ORG)
      Call pRpt.AddParam(txtSubOrgnName.text, FC_REPORTER_DIV)
      Call pRpt.AddParam(txtOrgnTelNo.text, FC_REPORTER_TEL)
      Call pRpt.AddParam(txtOrgnFaxNo.text, FC_REPORTER_FAX)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddRptParamHeaderType3")
   Err.Raise gErrhandler.LastErrNo, "AddRptParamHeaderType3", gErrhandler.LastErrMsg
End Sub

Private Sub AddRptParamHeaderType4(ByRef pRpt As clsReport)
On Error GoTo ErrHandle
   If Not pRpt Is Nothing Then
      Call pRpt.AddParam(txtHT4D1ApprName1.text, FC_APPROVE_NAME_1)
      Call pRpt.AddParam(txtHT4D1ApprPos1.text, FC_APPROVE_POS_1)
      
      Call pRpt.AddParam(txtHT4D2ApprName2.text, FC_APPROVE_NAME_2)
      Call pRpt.AddParam(txtHT4D2ApprPos2.text, FC_APPROVE_POS_2)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddRptParamHeaderType4")
   Err.Raise gErrhandler.LastErrNo, "AddRptParamHeaderType4", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultHeaderReportType1()
On Error GoTo ErrHandle
   
   txtFundCode1.text = GetFormConfigValue(FC_FUND_CODE)
   txtFundAccCode1.text = GetFormConfigValue(FC_ACCOUNT_SUBCODE)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultHeaderReportType1")
   Err.Raise gErrhandler.LastErrNo, "DefaultHeaderReportType1", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultHeaderReportType2()
On Error GoTo ErrHandle

   txtHT2D1Name.text = GetFormConfigValue(FC_TRANSFER_NAME)
   txtHT2D1Code.text = GetFormConfigValue(FC_TRANSFER_CODE)
   txtHT2D1Area.text = GetFormConfigValue(FC_TRANSFER_AREA)
   
   txtHT2D2Name.text = GetFormConfigValue(FC_OWNER_NAME)
   txtHT2D2Code.text = GetFormConfigValue(FC_OWNER_CODE)
   txtHT2D2Area.text = GetFormConfigValue(FC_OWNER_AREA)
   
   txtHT2D3Name.text = GetFormConfigValue(FC_ACCOUNT_NAME)
   txtHT2D3Code.text = GetFormConfigValue(FC_ACCOUNT_CODE)
   txtHT2D3Area.text = GetFormConfigValue(FC_ACCOUNT_SUBCODE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultHeaderReportType2")
   Err.Raise gErrhandler.LastErrNo, "DefaultHeaderReportType2", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultHeaderReportType3()
On Error GoTo ErrHandle

   txtOwnerName.text = GetFormConfigValue(FC_REPORT_OWNER_NAME)
   mskReportDate.text = ThaiDate((Left$(gCurrentDateTime, 10)))
   cboReportName.text = GetFormConfigValue(FC_REPORTER_NAME)
   txtReportPosition.text = GetFormConfigValue(FC_REPORTER_POS)
   txtOrgnName.text = GetFormConfigValue(FC_REPORTER_ORG)
   txtSubOrgnName.text = GetFormConfigValue(FC_REPORTER_DIV)
   txtOrgnTelNo.text = GetFormConfigValue(FC_REPORTER_TEL)
   txtOrgnFaxNo.text = GetFormConfigValue(FC_REPORTER_FAX)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultHeaderReportType3")
   Err.Raise gErrhandler.LastErrNo, "DefaultHeaderReportType3", gErrhandler.LastErrMsg
End Sub

Private Sub DefaultHeaderReportType4()
On Error GoTo ErrHandle
   
   txtHT4D1ApprName1.text = GetFormConfigValue(FC_APPROVE_NAME_1)
   txtHT4D1ApprPos1.text = GetFormConfigValue(FC_APPROVE_POS_1)
   txtHT4D2ApprName2.text = GetFormConfigValue(FC_APPROVE_NAME_2)
   txtHT4D2ApprPos2.text = GetFormConfigValue(FC_APPROVE_POS_2)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultHeaderReportType4")
   Err.Raise gErrhandler.LastErrNo, "DefaultHeaderReportType4", gErrhandler.LastErrMsg
End Sub

Private Function ValidateRptHeaderType1() As Boolean
On Error GoTo ErrHandle
   ValidateRptHeaderType1 = False
   
   If Trim$(txtFundCode1.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFundCode1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFundCode1.Enabled Then txtFundCode1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtFundAccCode1.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFundAccCode1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFundAccCode1.Enabled Then txtFundAccCode1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateRptHeaderType1 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRptHeaderType1")
   Err.Raise gErrhandler.LastErrNo, "ValidateRptHeaderType1", gErrhandler.LastErrMsg
End Function

Private Function ValidateRptHeaderType2() As Boolean
On Error GoTo ErrHandle
   ValidateRptHeaderType2 = False

   If Trim$(txtHT2D1Name.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D1.Caption & " " & lblHT2D1Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D1Name.Enabled Then txtHT2D1Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D1Code.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D1.Caption & " " & lblHT2D1Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D1Code.Enabled Then txtHT2D1Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D1Area.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D1.Caption & " " & lblHT2D1Area.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D1Area.Enabled Then txtHT2D1Area.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHT2D2Name.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D2.Caption & " " & lblHT2D2Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D2Name.Enabled Then txtHT2D2Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D2Code.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D2.Caption & " " & lblHT2D2Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D2Code.Enabled Then txtHT2D2Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D2Area.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D2.Caption & " " & lblHT2D2Area.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D2Area.Enabled Then txtHT2D2Area.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHT2D3Name.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D3.Caption & " " & lblHT2D3Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D3Name.Enabled Then txtHT2D3Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D3Code.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D3.Caption & " " & lblHT2D3Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D3Code.Enabled Then txtHT2D3Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D3Area.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType2D3.Caption & " " & lblHT2D3Area.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D3Area.Enabled Then txtHT2D3Area.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateRptHeaderType2 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRptHeaderType2")
   Err.Raise gErrhandler.LastErrNo, "ValidateRptHeaderType2", gErrhandler.LastErrMsg
End Function

Private Function ValidateRptHeaderType3() As Boolean
On Error GoTo ErrHandle
   ValidateRptHeaderType3 = False

   If Trim$(txtOwnerName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOwnerName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOwnerName.Enabled Then txtOwnerName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskReportDate, lblReportDate.Caption, True) Then
      mLock.UnlockUI
      If mskReportDate.Enabled Then mskReportDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboReportName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReportName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReportName.Enabled Then cboReportName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReportPosition.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReportPosition.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtReportPosition.Enabled Then txtReportPosition.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgnName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgnName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgnName.Enabled Then txtOrgnName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtSubOrgnName.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSubOrgnName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSubOrgnName.Enabled Then txtSubOrgnName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgnTelNo.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgnTelNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgnTelNo.Enabled Then txtOrgnTelNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgnFaxNo.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgnFaxNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOrgnFaxNo.Enabled Then txtOrgnFaxNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateRptHeaderType3 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRptHeaderType3")
   Err.Raise gErrhandler.LastErrNo, "ValidateRptHeaderType3", gErrhandler.LastErrMsg
End Function

Private Function ValidateRptHeaderType4() As Boolean
On Error GoTo ErrHandle
   ValidateRptHeaderType4 = False

   If Trim$(txtHT4D1ApprName1.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType4D1.Caption & " " & lblHT4D1ApprName1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT4D1ApprName1.Enabled Then txtHT4D1ApprName1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHT4D1ApprPos1.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType4D1.Caption & " " & lblHT4D1ApprPos1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT4D1ApprPos1.Enabled Then txtHT4D1ApprPos1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHT4D2ApprName2.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType4D2.Caption & " " & lblHT4D2ApprName2.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT4D2ApprName2.Enabled Then txtHT4D2ApprName2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHT4D2ApprPos2.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRptType4D2.Caption & " " & lblHT4D2ApprPos2.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT4D2ApprPos2.Enabled Then txtHT4D2ApprPos2.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateRptHeaderType4 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRptHeaderType4")
   Err.Raise gErrhandler.LastErrNo, "ValidateRptHeaderType4", gErrhandler.LastErrMsg
End Function
