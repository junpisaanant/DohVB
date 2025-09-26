VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS183 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7215
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7215
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   7290
      TabIndex        =   84
      Top             =   6660
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   0
      TabIndex        =   154
      Top             =   6480
      Width           =   5535
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   255
         Left            =   120
         TabIndex        =   81
         Top             =   210
         Width           =   1035
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   4800
         TabIndex        =   83
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1260
         TabIndex        =   82
         TabStop         =   0   'False
         Top             =   180
         Width           =   3450
         _ExtentX        =   6085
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
      TabIndex        =   143
      Top             =   9750
      Width           =   5445
      Begin VB.ComboBox cboBudgetEquipType129 
         Height          =   315
         Left            =   1140
         Style           =   2  'Dropdown List
         TabIndex        =   146
         Top             =   1110
         Width           =   1995
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   1890
         TabIndex        =   145
         TabStop         =   0   'False
         Top             =   390
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_ID129 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   1890
         TabIndex        =   144
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDescOrg129 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   147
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
         TabIndex        =   148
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
         TabIndex        =   149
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
         TabIndex        =   150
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
      Begin VB.Label Label48 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   270
         TabIndex        =   153
         Top             =   1170
         Width           =   915
      End
      Begin VB.Label Label45 
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน "
         Height          =   195
         Left            =   330
         TabIndex        =   152
         Top             =   420
         Width           =   885
      End
      Begin VB.Label Label44 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   810
         TabIndex        =   151
         Top             =   780
         Width           =   285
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
      Index           =   20
      Left            =   3810
      TabIndex        =   136
      Top             =   9540
      Width           =   5445
      Begin VB.ComboBox cboBudgetEquipType128 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   137
         Top             =   900
         Width           =   1995
      End
      Begin EMS.SmartTextBox txtEqTypeCode20_From 
         Height          =   315
         Left            =   1920
         TabIndex        =   138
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
         TabIndex        =   139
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
      Begin VB.Label Label47 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทเงิน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   142
         Top             =   960
         Width           =   915
      End
      Begin VB.Label Label821 
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   195
         Left            =   690
         TabIndex        =   141
         Top             =   570
         Width           =   1215
      End
      Begin VB.Label Label43 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   195
         Left            =   2760
         TabIndex        =   140
         Top             =   540
         Width           =   315
      End
   End
   Begin VB.CommandButton cmdEnd 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10230
      TabIndex        =   86
      Top             =   6660
      Width           =   1450
   End
   Begin VB.CommandButton cmdPreview 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวอย่างก่อนพิมพ์"
      Height          =   375
      Left            =   8760
      TabIndex        =   85
      Top             =   6660
      Width           =   1450
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   5580
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11715
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "เงื่อนไขการออกรายงาน"
         Height          =   5145
         Left            =   5640
         TabIndex        =   2
         Top             =   1290
         Width           =   5955
         Begin VB.Frame fraACCR128 
            BackColor       =   &H00C0FFFF&
            Height          =   945
            Left            =   120
            TabIndex        =   207
            Top             =   240
            Width           =   5655
            Begin VB.CommandButton cmdCalenAccr128 
               Height          =   315
               Left            =   4920
               Style           =   1  'Graphical
               TabIndex        =   208
               TabStop         =   0   'False
               Top             =   330
               Width           =   375
            End
            Begin EMS.SmartTextBox txtYearAccr128 
               Height          =   315
               Left            =   1290
               TabIndex        =   209
               Top             =   330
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
            Begin MSMask.MaskEdBox mskDateAccr128 
               Height          =   315
               Left            =   3750
               TabIndex        =   210
               Top             =   330
               Width           =   1155
               _ExtentX        =   2037
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblYearAccr128 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   212
               Top             =   390
               Width           =   975
            End
            Begin VB.Label lblDateAccr128 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "สิ้นสุด ณ วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2550
               TabIndex        =   211
               Top             =   390
               Width           =   1095
            End
         End
         Begin VB.Frame fraACCR126 
            BackColor       =   &H00C0FFFF&
            Height          =   765
            Left            =   90
            TabIndex        =   160
            Top             =   3780
            Width           =   5655
            Begin EMS.SmartTextBox txtBudgetYearR126 
               Height          =   315
               Left            =   1530
               TabIndex        =   62
               Top             =   240
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox txtSendNoR126 
               Height          =   315
               Left            =   3510
               TabIndex        =   63
               Top             =   240
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.Label lblSendNoR126 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "งวดที่"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3060
               TabIndex        =   162
               Top             =   300
               Width           =   375
            End
            Begin VB.Label lblBudgetYearR126 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   600
               TabIndex        =   161
               Top             =   300
               Width           =   870
            End
         End
         Begin VB.Frame fraACCR122_124 
            BackColor       =   &H00C0FFFF&
            Height          =   945
            Left            =   150
            TabIndex        =   40
            Top             =   660
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr122_124 
               Height          =   315
               Left            =   3810
               Style           =   2  'Dropdown List
               TabIndex        =   61
               Top             =   360
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearAccr122_124 
               Height          =   315
               Left            =   1290
               TabIndex        =   59
               Top             =   330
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
            Begin VB.Label Label33 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   2610
               TabIndex        =   88
               Top             =   390
               Width           =   1095
            End
            Begin VB.Label Label34 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   87
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR114_121 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   167
            Top             =   690
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr114_121 
               Height          =   315
               Left            =   1560
               TabIndex        =   58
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
               TabIndex        =   168
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR113 
            BackColor       =   &H00C0FFFF&
            Height          =   1215
            Left            =   90
            TabIndex        =   157
            Top             =   2550
            Width           =   5655
            Begin VB.CheckBox chkAccr113 
               BackColor       =   &H00C0FFFF&
               Caption         =   "แสดงข้อมูลเฉพาะเดือนที่เลือก"
               Height          =   315
               Left            =   1530
               TabIndex        =   57
               Top             =   720
               Width           =   2565
            End
            Begin VB.ComboBox cboMonthAccr113 
               Height          =   315
               Left            =   3540
               Style           =   2  'Dropdown List
               TabIndex        =   56
               Top             =   300
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearAccr113 
               Height          =   315
               Left            =   1530
               TabIndex        =   54
               Top             =   300
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.Label lblYearAccr113 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   600
               TabIndex        =   159
               Top             =   300
               Width           =   870
            End
            Begin VB.Label lblMonthAccr113 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   3045
               TabIndex        =   158
               Top             =   300
               Width           =   390
            End
         End
         Begin VB.Frame fraACCR112 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   89
            Top             =   690
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr112 
               Height          =   315
               Left            =   3840
               Style           =   2  'Dropdown List
               TabIndex        =   52
               Top             =   330
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearAccr112 
               Height          =   315
               Left            =   1560
               TabIndex        =   51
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
            Begin VB.Label Label27 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2760
               TabIndex        =   91
               Top             =   390
               Width           =   975
            End
            Begin VB.Label Label28 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   90
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR111 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   103
            Top             =   1110
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr111 
               Height          =   315
               Left            =   1560
               TabIndex        =   50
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
               TabIndex        =   104
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR110 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   105
            Top             =   690
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr110 
               Height          =   315
               Left            =   1560
               TabIndex        =   49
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
               TabIndex        =   106
               Top             =   360
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR109 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   92
            Top             =   600
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr109 
               Height          =   315
               Left            =   3840
               Style           =   2  'Dropdown List
               TabIndex        =   48
               Top             =   330
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtYearAccr109 
               Height          =   315
               Left            =   1560
               TabIndex        =   47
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
            Begin VB.Label Label21 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   94
               Top             =   390
               Width           =   975
            End
            Begin VB.Label Label24 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2760
               TabIndex        =   93
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR108 
            BackColor       =   &H00C0FFFF&
            Height          =   915
            Left            =   150
            TabIndex        =   95
            Top             =   570
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr108 
               Height          =   315
               Left            =   1560
               TabIndex        =   46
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
               TabIndex        =   96
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR107 
            BackColor       =   &H00C0FFFF&
            Height          =   945
            Left            =   120
            TabIndex        =   107
            Top             =   1050
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccr107 
               Height          =   315
               Left            =   1560
               TabIndex        =   45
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
               TabIndex        =   108
               Top             =   390
               Width           =   975
            End
         End
         Begin VB.Frame fraHRptType3 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ข้อมูลส่วนหัวรายงาน"
            Height          =   3045
            Left            =   150
            TabIndex        =   201
            Top             =   960
            Width           =   5655
            Begin VB.CommandButton cmdReportCalen 
               Height          =   315
               Left            =   3645
               Style           =   1  'Graphical
               TabIndex        =   74
               Top             =   630
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOwnerName 
               Height          =   315
               Left            =   2460
               TabIndex        =   72
               Top             =   240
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
               TabIndex        =   73
               Top             =   630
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
               TabIndex        =   75
               Top             =   1020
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
               TabIndex        =   76
               Top             =   1410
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
               TabIndex        =   77
               Top             =   1800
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
               TabIndex        =   78
               Top             =   2190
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
               TabIndex        =   79
               Top             =   2580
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
               TabIndex        =   80
               Top             =   2580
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
               TabIndex        =   163
               Top             =   2640
               Width           =   675
            End
            Begin VB.Label lblOrgnTelNo 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "โทรศัพท์"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   164
               Top             =   2640
               Width           =   675
            End
            Begin VB.Label lblSubOrgnName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วน/กอง/สำนัก"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1140
               TabIndex        =   165
               Top             =   2250
               Width           =   1245
            End
            Begin VB.Label lblOrgnName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1620
               TabIndex        =   166
               Top             =   1860
               Width           =   765
            End
            Begin VB.Label lblReportPosition 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1680
               TabIndex        =   206
               Top             =   1470
               Width           =   705
            End
            Begin VB.Label lblReportName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ชื่อผู้รายงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1500
               TabIndex        =   205
               Top             =   1050
               Width           =   885
            End
            Begin VB.Label lblReportDate 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "วัน/เดือน/ปี ที่รายงาน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   510
               TabIndex        =   203
               Top             =   660
               Width           =   1875
            End
            Begin VB.Label lblOwnerName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วนราชการ/รัฐวิสาหกิจเจ้าสังกัด"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   90
               TabIndex        =   202
               Top             =   300
               Width           =   2295
            End
         End
         Begin VB.Frame fraHRptType1 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ข้อมูลส่วนชื่อรายงาน"
            Height          =   645
            Left            =   150
            TabIndex        =   185
            Top             =   4800
            Width           =   5655
            Begin EMS.SmartTextBox txtFundCode1 
               Height          =   315
               Left            =   1260
               TabIndex        =   53
               Top             =   210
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
               TabIndex        =   55
               Top             =   210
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
               TabIndex        =   187
               Top             =   270
               Width           =   1095
            End
            Begin VB.Label lblFundAccCode1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "รหัสบัญชีย่อย"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   3030
               TabIndex        =   186
               Top             =   270
               Width           =   945
            End
         End
         Begin VB.Frame fraHRptType2 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ข้อมูลส่วนหัวรายงาน"
            Height          =   3555
            Left            =   150
            TabIndex        =   188
            Top             =   1290
            Width           =   5655
            Begin VB.Frame fraHRtpType2D3 
               BackColor       =   &H00C0FFFF&
               Caption         =   "บัญชีผู้ขอโอน"
               Height          =   1065
               Left            =   150
               TabIndex        =   197
               Top             =   2370
               Width           =   5355
               Begin EMS.SmartTextBox txtHT2D3Name 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   69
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
                  TabIndex        =   70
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
                  TabIndex        =   71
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
                  TabIndex        =   200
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
                  TabIndex        =   199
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
                  TabIndex        =   198
                  Top             =   330
                  Width           =   225
               End
            End
            Begin VB.Frame fraHRtpType2D2 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วนราชการเจ้าของบัญชี"
               Height          =   1065
               Left            =   150
               TabIndex        =   193
               Top             =   1290
               Width           =   5355
               Begin EMS.SmartTextBox txtHT2D2Name 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   66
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
                  TabIndex        =   67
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
                  TabIndex        =   68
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
                  TabIndex        =   196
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
                  TabIndex        =   195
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
                  TabIndex        =   194
                  Top             =   690
                  Width           =   975
               End
            End
            Begin VB.Frame fraHRtpType2D1 
               BackColor       =   &H00C0FFFF&
               Caption         =   "ส่วนราชการผู้โอน"
               Height          =   1065
               Left            =   150
               TabIndex        =   189
               Top             =   210
               Width           =   5355
               Begin EMS.SmartTextBox txtHT2D1Name 
                  Height          =   315
                  Left            =   1110
                  TabIndex        =   60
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
                  TabIndex        =   64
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
                  TabIndex        =   65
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
                  TabIndex        =   192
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
                  TabIndex        =   191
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
                  TabIndex        =   190
                  Top             =   330
                  Width           =   225
               End
            End
         End
         Begin VB.Frame fraACCF102 
            BackColor       =   &H00C0FFFF&
            Height          =   645
            Left            =   150
            TabIndex        =   131
            Top             =   510
            Width           =   5655
            Begin EMS.SmartTextBox txtYearAccf102 
               Height          =   315
               Left            =   1260
               TabIndex        =   43
               Top             =   210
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
               TabIndex        =   44
               Top             =   210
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
               Caption         =   "ครั้งที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1350
               TabIndex        =   133
               Top             =   270
               Width           =   1095
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   132
               Top             =   270
               Width           =   915
            End
         End
         Begin VB.Frame fraACCR102 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   30
            Top             =   270
            Width           =   5655
            Begin VB.CheckBox chkOptionAccr102 
               BackColor       =   &H00C0FFFF&
               Caption         =   "แสดงเฉพาะหน่วยงานที่มีการจัดสรรเงินฯ"
               Height          =   375
               Left            =   2070
               TabIndex        =   32
               Top             =   270
               Width           =   3225
            End
            Begin VB.CommandButton cmdOrgSearch11 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   35
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch12 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   41
               Top             =   1050
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR102 
               Height          =   315
               Left            =   2490
               TabIndex        =   37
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
            Begin MSMask.MaskEdBox mskOrgCodeR102 
               Height          =   315
               Left            =   1260
               TabIndex        =   33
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
               TabIndex        =   31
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
               TabIndex        =   42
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
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               TabIndex        =   39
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
               TabIndex        =   34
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
               TabIndex        =   36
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
               TabIndex        =   38
               Top             =   360
               Width           =   915
            End
         End
         Begin VB.Frame fraACCR101 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   3
            Top             =   480
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch1 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   5
               TabStop         =   0   'False
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch2 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   4
               TabStop         =   0   'False
               Top             =   1050
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR101 
               Height          =   315
               Left            =   2505
               TabIndex        =   6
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
            Begin MSMask.MaskEdBox mskOrgCodeR101 
               Height          =   315
               Left            =   1260
               TabIndex        =   7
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
               TabIndex        =   8
               Top             =   300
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
            Begin EMS.SmartTextBox txtSendNoAccr101 
               Height          =   315
               Left            =   2520
               TabIndex        =   9
               Top             =   270
               Width           =   495
               _ExtentX        =   873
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
            Begin EMS.SmartTextBox txtOrgName2R101 
               Height          =   315
               Left            =   2490
               TabIndex        =   10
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
            Begin MSMask.MaskEdBox mskOrgCode2R101 
               Height          =   315
               Left            =   1260
               TabIndex        =   11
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
            Begin VB.Label Label93 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   15
               Top             =   1080
               Width           =   405
            End
            Begin VB.Label Label90 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   150
               TabIndex        =   14
               Top             =   750
               Width           =   1065
            End
            Begin VB.Label Label89 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ครั้งที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1920
               TabIndex        =   13
               Top             =   330
               Width           =   555
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   12
               Top             =   360
               Width           =   915
            End
         End
         Begin VB.Frame fraACCR104 
            BackColor       =   &H00C0FFFF&
            Height          =   1215
            Left            =   210
            TabIndex        =   109
            Top             =   1320
            Width           =   5655
            Begin VB.ComboBox cboMonthAccr104 
               Height          =   315
               Left            =   3810
               Style           =   2  'Dropdown List
               TabIndex        =   111
               Top             =   750
               Width           =   1485
            End
            Begin VB.CommandButton cmdOrgSearch4 
               Caption         =   "..."
               Height          =   315
               Left            =   2070
               TabIndex        =   110
               TabStop         =   0   'False
               Top             =   330
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR104 
               Height          =   315
               Left            =   2490
               TabIndex        =   112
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
               TabIndex        =   113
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
               TabIndex        =   114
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
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   180
               TabIndex        =   117
               Top             =   420
               Width           =   1065
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2610
               TabIndex        =   116
               Top             =   780
               Width           =   1095
            End
            Begin VB.Label Label7 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   115
               Top             =   810
               Width           =   975
            End
         End
         Begin VB.Frame fraACCR106 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   97
            Top             =   750
            Width           =   5655
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   1
               Left            =   4155
               Style           =   1  'Graphical
               TabIndex        =   100
               TabStop         =   0   'False
               Top             =   300
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch7 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   99
               TabStop         =   0   'False
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch8 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   98
               TabStop         =   0   'False
               Top             =   1050
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR106 
               Height          =   315
               Left            =   2475
               TabIndex        =   101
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
               TabIndex        =   102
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
               TabIndex        =   169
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
               TabIndex        =   170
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
               TabIndex        =   171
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
               TabIndex        =   172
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
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   780
               TabIndex        =   173
               Top             =   1080
               Width           =   405
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   150
               TabIndex        =   174
               Top             =   750
               Width           =   1065
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2370
               TabIndex        =   175
               Top             =   330
               Width           =   495
            End
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   176
               Top             =   360
               Width           =   915
            End
         End
         Begin VB.Frame fraACCR105 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   90
            TabIndex        =   16
            Top             =   720
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch6 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   19
               TabStop         =   0   'False
               Top             =   1050
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch5 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   18
               TabStop         =   0   'False
               Top             =   660
               Width           =   375
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   315
               Index           =   0
               Left            =   4155
               Style           =   1  'Graphical
               TabIndex        =   17
               TabStop         =   0   'False
               Top             =   300
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameR105 
               Height          =   315
               Left            =   2475
               TabIndex        =   20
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
               TabIndex        =   21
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
               TabIndex        =   22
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
               TabIndex        =   23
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
               TabIndex        =   24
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
               TabIndex        =   25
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
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   29
               Top             =   360
               Width           =   915
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "วันที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2370
               TabIndex        =   28
               Top             =   330
               Width           =   495
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   150
               TabIndex        =   27
               Top             =   750
               Width           =   1065
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ถึง"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   780
               TabIndex        =   26
               Top             =   1080
               Width           =   405
            End
         End
         Begin VB.Frame fraACCR103 
            BackColor       =   &H00C0FFFF&
            Height          =   1215
            Left            =   180
            TabIndex        =   177
            Top             =   1140
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch3 
               Caption         =   "..."
               Height          =   315
               Left            =   2070
               TabIndex        =   178
               TabStop         =   0   'False
               Top             =   330
               Width           =   375
            End
            Begin VB.ComboBox cboMonthAccr103 
               Height          =   315
               Left            =   3810
               Style           =   2  'Dropdown List
               TabIndex        =   179
               Top             =   750
               Width           =   1485
            End
            Begin EMS.SmartTextBox txtOrgNameR103 
               Height          =   315
               Left            =   2505
               TabIndex        =   180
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
               TabIndex        =   181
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
               TabIndex        =   182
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
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปี"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   183
               Top             =   810
               Width           =   975
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "เดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   2610
               TabIndex        =   184
               Top             =   780
               Width           =   1095
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   180
               TabIndex        =   204
               Top             =   390
               Width           =   1065
            End
         End
         Begin VB.Frame fraACCF101 
            BackColor       =   &H00C0FFFF&
            Height          =   1695
            Left            =   150
            TabIndex        =   118
            Top             =   540
            Width           =   5655
            Begin VB.CommandButton cmdOrgSearch10 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   120
               TabStop         =   0   'False
               Top             =   1050
               Width           =   375
            End
            Begin VB.CommandButton cmdOrgSearch9 
               Caption         =   "..."
               Height          =   315
               Left            =   2040
               TabIndex        =   119
               TabStop         =   0   'False
               Top             =   660
               Width           =   375
            End
            Begin EMS.SmartTextBox txtOrgNameF101 
               Height          =   315
               Left            =   2505
               TabIndex        =   121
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
            Begin MSMask.MaskEdBox mskOrgCodeF101 
               Height          =   315
               Left            =   1260
               TabIndex        =   122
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
               TabIndex        =   123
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
               TabIndex        =   124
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
               TabIndex        =   125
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
            Begin MSMask.MaskEdBox mskOrgCode2F101 
               Height          =   315
               Left            =   1260
               TabIndex        =   126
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
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   130
               Top             =   360
               Width           =   915
            End
            Begin VB.Label Label17 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "งวดที่"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1350
               TabIndex        =   129
               Top             =   330
               Width           =   1095
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               Caption         =   "หน่วยงาน"
               ForeColor       =   &H00400000&
               Height          =   195
               Left            =   150
               TabIndex        =   128
               Top             =   750
               Width           =   1065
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
         End
      End
      Begin VB.Frame franame 
         BackColor       =   &H00FFFFFF&
         Height          =   1125
         Left            =   5640
         TabIndex        =   134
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
            Height          =   915
            Left            =   60
            TabIndex        =   135
            Top             =   150
            Width           =   5805
         End
      End
      Begin MSComctlLib.TreeView treeReport 
         Height          =   6195
         Left            =   150
         TabIndex        =   0
         Top             =   240
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   10927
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
   Begin VB.Label Label102 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Caption         =   "เลขที่เช็ค"
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   156
      Top             =   0
      Width           =   1095
   End
   Begin VB.Label Label23 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00C0FFFF&
      Caption         =   "ปีงบประมาณ"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   0
      TabIndex        =   155
      Top             =   0
      Width           =   975
   End
End
Attribute VB_Name = "frmACCS183"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS183"
Private Const SCREEN_ID = "ACCS183"
Private Const TITLE_NAME = "รายงานส่วนกลาง"

Private rpt As clsReport
Private mErrCode As Long

Dim FlagLoad_Record As Boolean

Private mCurent_key_Report As String
Private mCOrg As clsOrg

Dim FlagSelectRpt As Boolean
Dim mSCREEN_id As String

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
      txtToFile.text = gAppPathReport & mCurent_key_Report & ".csv"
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

Private Sub cmdCalenAccr128_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDateAccr128)
   If mskDateAccr128.Enabled Then mskDateAccr128.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalenAccr128_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub cmdOrgSearch1_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR101, txtOrgNameR101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch10_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode2F101, txtOrgName2F101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch11_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR102, txtOrgNameR102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch11_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch12_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode2R102, txtOrgName2R102)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch12_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch2_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode2R101, txtOrgName2R101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch3_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR103, txtOrgNameR103)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch4_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR104, txtOrgNameR104)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch5_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR105, txtOrgNameR105)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch6_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode2R105, txtOrgName2R105)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch6_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch7_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeR106, txtOrgNameR106)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch7_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch8_Click()
On Error GoTo ErrHandle

   Call OnCmdOrgClick(mskOrgCode2R106, txtOrgName2R106)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch8_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgSearch9_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCodeF101, txtOrgNameF101)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgSearch9_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
'#############  validate report  ################
   If Not Validate_Data_Preview Then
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
      frmPreview.mSVSP.filename = Trim$(txtToFile.text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
'#############  Load Form Preview ################
   
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   

   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP
      
'#############  Preview report  ################
   If rpt.Previews(mErrCode) Then
      If Not mCurent_key_Report = "ACCR126" And _
         Not mCurent_key_Report = "ACCR130" Then
         Call Openform_Child(frmPreview, frmMain.hwnd, True)
      ElseIf Not mErrCode = RET_DATA_NOT_FOUND Then
         Dim strName As String
         If mCurent_key_Report = "ACCR126" Then strName = "สรุปโอนขายบิล"
         If mCurent_key_Report = "ACCR130" Then strName = "รายงานการเบิกจ่ายเงินทุนหมุนเวียน"
         Call GetResMsg(0, GetMsg(Export_Complete, strName), "", _
                        vbInformation, MSG_TITLE_INFORMATION)
      End If
   End If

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

Private Function Validate_Data_Preview() As Boolean
On Error GoTo ErrHandle
Validate_Data_Preview = False
Dim cClsOrg As clsOrg
Dim WhichError As Enum_ErrorType
Set cClsOrg = New clsOrg
   Select Case mCurent_key_Report '
   
      Case "ACCF101"
         If Trim$(txtYearAccf101.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccf101.SetFocus
            GoTo BEFORE_EXIT
         End If
               
         If Trim$(txtSendNoAccf101.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSendNoAccf101.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
      Case "ACCF102"
         If Trim$(txtYearAccf102.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccf102.SetFocus
            GoTo BEFORE_EXIT
         End If
               
         If Trim$(txtSendNoAccf102.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSendNoAccf102.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
         If Not ValidateRptHeaderType1() Then
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateRptHeaderType2() Then
            GoTo BEFORE_EXIT
         End If
                  
      Case "ACCR101"
         If Trim$(txtYearAccr101.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr101.SetFocus
            GoTo BEFORE_EXIT
         End If
               
         If Trim$(txtSendNoAccr101.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtSendNoAccr101.SetFocus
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
         If Trim$(txtYearAccr103.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr103.SetFocus
            GoTo BEFORE_EXIT
         End If
               
         If Trim$(cboMonthAccr103.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonthAccr103.SetFocus
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR104"
         If Trim$(txtYearAccr104.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr104.SetFocus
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
         
         If Not AccValidate_Org_Ex(mskOrgCodeR105, txtOrgNameR105, "หน่วยงาน", True) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskOrgCodeR105.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrgCode2R105, txtOrgName2R105, "หน่วยงานที่ถึง", True) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยงานที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskOrgCode2R105.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
      Case "ACCR106"
         If Trim$(txtYearAccr106.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr106.SetFocus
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
               
         If Not AccValidate_Org_Ex(mskOrgCodeR106, txtOrgNameR106, "หน่วยงาน (จาก)", True) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskOrgCodeR106.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrgCode2R106, txtOrgName2R106, "หน่วยงาน (ถึง)", True) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยงานที่ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskOrgCode2R106.SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR107"
         If Trim$(txtYearAccr107.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr107.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr107.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr107.Visible And txtYearAccr107.Enabled Then
               txtYearAccr107.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateRptHeaderType3() Then
            GoTo BEFORE_EXIT
         End If

      Case "ACCR108"
         If Trim$(txtYearAccr108.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr108.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr108.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr108.Visible And txtYearAccr108.Enabled Then
               txtYearAccr108.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR109"
         If Trim$(txtYearAccr109.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr109.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr109.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr109.Visible And txtYearAccr109.Enabled Then
               txtYearAccr109.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If Trim$(cboMonthAccr109.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonthAccr109.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateRptHeaderType3() Then
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR110"
         If Trim$(txtYearAccr110.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr110.SetFocus
            GoTo BEFORE_EXIT
         End If
        
         If Not AccValidate_Lengh(txtYearAccr110.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr110.Visible And txtYearAccr110.Enabled Then
               txtYearAccr110.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateRptHeaderType3() Then
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR111"
         If Trim$(txtYearAccr111.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr111.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr111.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr111.Visible And txtYearAccr111.Enabled Then
               txtYearAccr111.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR112"
         If Trim$(txtYearAccr112.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr112.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr112.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr112.Visible And txtYearAccr112.Enabled Then
               txtYearAccr112.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If Trim$(cboMonthAccr112.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            cboMonthAccr112.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not ValidateRptHeaderType3() Then
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR113"
         If Not AccValidate_Lengh(txtYearAccr113.text, lblYearAccr113.Caption, 4, 4, True) Then
            mLock.UnlockUI
            If txtYearAccr113.Visible And txtYearAccr113.Enabled Then
               txtYearAccr113.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboMonthAccr113.listindex < 0 Then
            MsgBox GetMsg(Missing_Data, lblMonthAccr113.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboMonthAccr113.Visible And cboMonthAccr113.Enabled Then
               cboMonthAccr113.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR114"
         If Trim$(txtYearAccr114_121.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Len(txtYearAccr114_121.text) <> 4 Then
            If MsgBox(GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), vbYesNo + vbQuestion + vbDefaultButton2, "") = vbNo Then GoTo BEFORE_EXIT
            mLock.UnlockUI
            If txtYearAccr114_121.Enabled Then txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
'      Case "ACCR115"
'         If Trim$(txtYearAccr114_121.text) = "" Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            txtYearAccr114_121.SetFocus
'            GoTo BEFORE_EXIT
'         End If
'
'         If Not AccValidate_Lengh(txtYearAccr114_121.text, "ปีงบประมาณ", 4, 4, True, True) Then
'            mLock.UnlockUI
'            If txtYearAccr114_121.Visible And txtYearAccr114_121.Enabled Then
'               txtYearAccr114_121.SetFocus
'            End If
'            GoTo BEFORE_EXIT
'         End If
               
      Case "ACCR116"
         If Trim$(txtYearAccr114_121.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr114_121.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr114_121.Visible And txtYearAccr114_121.Enabled Then
               txtYearAccr114_121.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR117"
         If Trim$(txtYearAccr114_121.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr114_121.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr114_121.Visible And txtYearAccr114_121.Enabled Then
               txtYearAccr114_121.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR118"
         If Trim$(txtYearAccr114_121.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr114_121.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr114_121.Visible And txtYearAccr114_121.Enabled Then
               txtYearAccr114_121.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR119"
         If Trim$(txtYearAccr114_121.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr114_121.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr114_121.Visible And txtYearAccr114_121.Enabled Then
               txtYearAccr114_121.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR120"
         If Trim$(txtYearAccr114_121.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr114_121.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr114_121.Visible And txtYearAccr114_121.Enabled Then
               txtYearAccr114_121.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR121"
         If Trim$(txtYearAccr114_121.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr114_121.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr114_121.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr114_121.Visible And txtYearAccr114_121.Enabled Then
               txtYearAccr114_121.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR122"
         If Trim$(txtYearAccr122_124.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr122_124.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr122_124.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr122_124.Visible And txtYearAccr122_124.Enabled Then
               txtYearAccr122_124.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR123"
         If Trim$(txtYearAccr122_124.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr122_124.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr122_124.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr122_124.Visible And txtYearAccr122_124.Enabled Then
               txtYearAccr122_124.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
      Case "ACCR124"
         If Trim$(txtYearAccr122_124.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr122_124.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr122_124.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr122_124.Visible And txtYearAccr122_124.Enabled Then
               txtYearAccr122_124.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboMonthAccr122_124.listindex = -1 Then
            MsgBox GetMsg(Require_Data_Combo, "เดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboMonthAccr122_124.Enabled And cboMonthAccr122_124.Visible Then
               cboMonthAccr122_124.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
        
      Case "ACCR126"
         If Not AccValidate_Lengh(txtBudgetYearR126.text, lblBudgetYearR126.Caption, 4, 4, True, True) Then
            mLock.UnlockUI
            If txtBudgetYearR126.Visible And txtBudgetYearR126.Enabled Then
               txtBudgetYearR126.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtToFile.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ที่อยู่นำออกไฟล์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If chkToFile.Visible And chkToFile.Enabled Then
               chkToFile.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR127"
         If Trim$(txtYearAccr122_124.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr122_124.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr122_124.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr122_124.Visible And txtYearAccr122_124.Enabled Then
               txtYearAccr122_124.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

      Case "ACCR128", "ACCR129"
         If Trim$(txtYearAccr128.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr128.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr128.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr128.Visible And txtYearAccr128.Enabled Then
               txtYearAccr128.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mskDateAccr128.text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, "สิ้นสุด ณ วันที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDateAccr128.SetFocus
            GoTo BEFORE_EXIT
         End If
               
         If Not AccValidate_Date_InBudgetYear(mskDateAccr128.text, txtYearAccr128.text, "สิ้นสุด ณ วันที่", True) Then
            mLock.UnlockUI
            mskDateAccr128.SetFocus
            GoTo BEFORE_EXIT
         End If
         
      Case "ACCR130"
         If Trim$(txtYearAccr122_124.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYearAccr122_124.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtYearAccr122_124.text, "ปีงบประมาณ", 4, 4, True, True) Then
            mLock.UnlockUI
            If txtYearAccr122_124.Visible And txtYearAccr122_124.Enabled Then
               txtYearAccr122_124.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboMonthAccr122_124.listindex = -1 Then
            MsgBox GetMsg(Require_Data_Combo, "เดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboMonthAccr122_124.Enabled And cboMonthAccr122_124.Visible Then
               cboMonthAccr122_124.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Trim$(txtToFile.text) = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ที่อยู่นำออกไฟล์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If chkToFile.Visible And chkToFile.Enabled Then
               chkToFile.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
   End Select

Validate_Data_Preview = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data_Preview")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data_Preview", gErrhandler.LastErrMsg
End Function

Private Sub LoadCbo()
On Error GoTo ErrHandle

    Call LoadComboBudgetMonth(cboMonthAccr103)
    Call LoadComboBudgetMonth(cboMonthAccr104)
    Call LoadComboBudgetMonth(cboMonthAccr109)
    Call LoadComboBudgetMonth(cboMonthAccr112)
    Call LoadComboBudgetMonth(cboMonthAccr122_124, , True)
    Call LoadComboBudgetMonth(cboMonthAccr113)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCbo")
   Err.Raise gErrhandler.LastErrNo, "LoadCbo", gErrhandler.LastErrMsg
End Sub

Private Sub DisabledMskOrg()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me.Controls
      'If TextStartWith(obj.name, "mskOrgCode") Then
      '   obj.Enabled = False
      'End If
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisabledMskOrg")
   Err.Raise gErrhandler.LastErrNo, "DisabledMskOrg", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Data_Preview Then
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
      frmPreview.mSVSP.filename = Trim$(txtToFile.text)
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim i As Long

   Call SetSmartTextBoxProperty(txtToFile, txtToFile.TabIndex, , , gMaxLengthRemark250)

   Set mCOrg = New clsOrg
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalenAccr128.Picture = LoadResPicture("CALENDAR", 0)
   cmdReportCalen.Picture = LoadResPicture("CALENDAR", 0)
      
   Call InitForm_Style(Me, True, True)
   
   mSCREEN_id = SCREEN_ID & "-" & gCurrBudgetEquipType
   
   Set mFCCArray = New CgrdArray
   Call mFCCArray.Init(COL.C_COUNT)
   
   cboReportName.Clone = gCboOfficer
   cboReportName.LockLevel = cbsOffice
   
   Call SetHideFra
   
   Select Case Trim(frmMain.lblBudEquipType.Caption)
      Case "ทั้งหมด" 'งานเงินทุน
         Call LoadCenterBudgetReport
   End Select
   
   Call LoadFormConfigData
   Call LoadCenterBudgetReport
   Call LoadCbo
   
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

Private Sub LoadCenterBudgetReport()
On Error GoTo ErrHandle
Dim i As Integer
   
   Call SetHideFra
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "ACCS183", "รายงานในระบบงบประมาณ"
   
   With treeReport

      .Nodes.Add "ACCS183", tvwChild, "ACCF102", (i + 1) & ".ใบแจ้งการขอโอนขายบิล"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR102", (i + 1) & ".รายงานสรุปข้อมูลกำหนดวงเงิน"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR107", (i + 1) & ".รายงานแผนการใช้จ่ายเงินนอกงบประมาณประเภททุนหมุนเวียน ที่ขอประมาณการรายจ่ายกับกระทรวงการคลัง"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR108", (i + 1) & ".รายงานสรุปผลการใช้จ่ายเงินนอกงบประมาณประจำปี"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR109", (i + 1) & ".รายงานผลการใช้จ่ายเงินนอกงบประมาณรายเดือน"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR110", (i + 1) & ".รายงานแผนการรับเงินนอกงบประมาณประเภททุนหมุนเวียน ที่ขอประมาณการรายจ่ายกับกระทรวงการคลัง"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR111", (i + 1) & ".รายงานสรุปผลการรับเงินนอกงบประมาณประจำปี"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR112", (i + 1) & ".รายงานผลการรับเงินนอกงบประมาณรายเดือน"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR113", (i + 1) & ".รายงานสถานะการเงิน"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR114", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 1 ระบุผลผลิต/ หน่วยนับ / ปริมาณ / กิจกรรม, ตารางที่ 2 กำหนดหน่วยงานหลัก / หน่วยงานสนับสนุน"
      i = i + 1
      '.Nodes.Add "ACCS183", tvwChild, "ACCR115", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 2 กำหนดหน่วยงานหลัก / หน่วยงานสนับสนุน"
      'i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR116", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 3 ข้อมูลค่าใช้จ่าย (จากงบการเงิน) จำแนกตามงบรายจ่าย"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR117", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 4 กระจายค่าใช้จ่ายเข้าหน่วยงานหลัก และ หน่วยงานสนับสนุน"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR118", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 5 แสดงการกระจายต้นทุนของหน่วยงานสนับสนุนเข้าหน่วยงานหลัก ตามสัดส่วนภาระงาน"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR119", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 6 แสดงการปันส่วนต้นทุนของหน่วยงานหลักหลังรับต้นทุน จากหน่วยงานสนับสนุนเข้าสู่กิจกรรม"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR120", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 7 แสดงการเชื่อมโยงต้นทุนกิจกรรมเข้าสู่ผลผลิต"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR121", (i + 1) & ".รายงานการคำนวณต้นทุนผลผลิต ตารางที่ 8 การแสดงยอดรวมประมาณการต้นทุนผลผลิต เพื่อให้กรอกแบบฟอร์มคำขอประมาณการรายจ่ายประจำปีงบประมาณ"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR122", (i + 1) & ".แบบสรุปคำขอประมาณการรายจ่ายของทุนหมุนเวียน ตารางที่ 2 ประมาณการรายจ่าย ประจำปีงบประมาณ จำแนกตามผลผลิต / โครงการ กิจกรรมหลัก และงบรายจ่าย"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR123", (i + 1) & ".แบบสรุปคำขอประมาณการรายจ่ายของทุนหมุนเวียน ตารางที่ 3 กรอบเป้าหมายผลผลิต และประมาณการรายจ่ายล่วงหน้า จำแนกตามผลผลิต"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR124", (i + 1) & ".แบบสรุปคำขอประมาณการรายจ่ายของทุนหมุนเวียน ตารางที่ 11รายละเอียดผลการดำเนินงาน รวมทุกผลผลิต / โครงการ"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR126", (i + 1) & ".สรุปโอนขายบิล"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR127", (i + 1) & ".รายงานผลรวมการใช้จ่ายเงินทุนหมุนเวียนค่าเครื่องจักรกล ของส่วนกลางและภูมิภาค"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR128", (i + 1) & ".รายงานเงินประมาณการรายจ่ายเงินคงเหลือประจำปีงบประมาณ"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR129", (i + 1) & ".รายงานการผูกพันเงินประมาณการรายจ่ายประจำปี"
      i = i + 1
      .Nodes.Add "ACCS183", tvwChild, "ACCR130", (i + 1) & ".รายงานการเบิกจ่ายเงินทุนหมุนเวียน"
      i = i + 1
      treeReport.Nodes(1).Expanded = True
        
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCenterBudgetReport")
   Err.Raise gErrhandler.LastErrNo, "LoadCenterBudgetReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmACCS183 = Nothing
   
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

Private Sub TreenReportClick()
On Error GoTo ErrHandle

Dim TabIndex As Integer

   'ซ่อน
   Call SetHideFra
   
   mCurent_key_Report = treeReport.SelectedItem.Key
   chkToFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
   cmdPreview.Caption = "ตัวอย่างก่อนพิมพ์"
   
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
   fraACCR113.Visible = False
   fraACCR114_121.Visible = False
   fraACCR122_124.Visible = False
   fraACCR126.Visible = False
   fraACCR128.Visible = False
   
   fraHRptType1.Visible = False
   fraHRptType2.Visible = False
   fraHRptType3.Visible = False
   
   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
      Case "ACCF101"
         fraCondition.Visible = True
         fraACCF101.Visible = True
         mLock.UnlockUI
         mskOrgCodeF101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeF101.tag = gUser.ORG_ID
         txtOrgNameF101.text = gUser.Org_name
         mskOrgCode2F101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2F101.tag = gUser.ORG_ID
         txtOrgName2F101.text = gUser.Org_name
         txtYearAccf101.SetFocus
         
      Case "ACCF102"
         Call DefaultHeaderReportType1
         Call DefaultHeaderReportType2
         
         fraCondition.Visible = True
         fraACCF102.Visible = True
         fraHRptType1.Visible = True
         fraHRptType2.Visible = True
         Call SetPostion(fraACCF102)
         Call SetFramePos(fraHRptType1, fraACCF102)
         Call SetFramePos(fraHRptType2, fraHRptType1)
         mLock.UnlockUI
         txtYearAccf102.SetFocus
         
      Case "ACCR101"
         fraCondition.Visible = True
         fraACCR101.Visible = True
         mLock.UnlockUI
         mskOrgCodeR101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR101.tag = gUser.ORG_ID
         txtOrgNameR101.text = gUser.Org_name
         mskOrgCode2R101.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R101.tag = gUser.ORG_ID
         txtOrgName2R101.text = gUser.Org_name
         txtYearAccr101.SetFocus
      
      Case "ACCR102"
         fraCondition.Visible = True
         fraACCR102.Visible = True
         Call SetPostion(fraACCR102)
         mLock.UnlockUI
         mskOrgCodeR102.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR102.tag = gUser.ORG_ID
         txtOrgNameR102.text = gUser.Org_name
         mskOrgCode2R102.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R102.tag = gUser.ORG_ID
         txtOrgName2R102.text = gUser.Org_name
         Call SetSmartTextBoxProperty(txtOrgNameR102, TabIndex, True)
         Call SetSmartTextBoxProperty(txtOrgName2R102, TabIndex, True)
         txtYearAccr102.text = gUser.Default_Budget_Year
         txtYearAccr102.SetFocus
     
      Case "ACCR103"
         fraCondition.Visible = True
         fraACCR103.Visible = True
         mLock.UnlockUI
         mskOrgCodeR103.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR103.tag = gUser.ORG_ID
         txtOrgNameR103.text = gUser.Org_name
         mskOrgCodeR103.SetFocus
         
      Case "ACCR104"
         fraCondition.Visible = True
         fraACCR104.Visible = True
         mLock.UnlockUI
         mskOrgCodeR104.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR104.tag = gUser.ORG_ID
         txtOrgNameR104.text = gUser.Org_name
         mskOrgCodeR104.SetFocus
         
      Case "ACCR105"
         fraCondition.Visible = True
         fraACCR105.Visible = True
         mLock.UnlockUI
         mskOrgCodeR105.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR105.tag = gUser.ORG_ID
         txtOrgNameR105.text = gUser.Org_name
         mskOrgCode2R105.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R105.tag = gUser.ORG_ID
         txtOrgName2R105.text = gUser.Org_name
         txtYearAccr105.SetFocus
      
      
      Case "ACCR106"
         fraCondition.Visible = True
         fraACCR106.Visible = True
         mLock.UnlockUI
         mskOrgCodeR106.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCodeR106.tag = gUser.ORG_ID
         txtOrgNameR106.text = gUser.Org_name
         mskOrgCode2R106.text = Format_Org(gUser.ORG_FULLCODE)
         mskOrgCode2R106.tag = gUser.ORG_ID
         txtOrgName2R106.text = gUser.Org_name
         txtYearAccr106.SetFocus
         
      Case "ACCR107"
         Call DefaultHeaderReportType3
      
         fraCondition.Visible = True
         fraACCR107.Visible = True
         fraHRptType3.Visible = True
         Call SetPostion(fraACCR107)
         Call SetFramePos(fraHRptType3, fraACCR107)
         mLock.UnlockUI
         txtYearAccr107.SetFocus
         
      Case "ACCR108"
         fraCondition.Visible = True
         fraACCR108.Visible = True
         Call SetPostion(fraACCR108)
         mLock.UnlockUI
         txtYearAccr108.SetFocus
         
      Case "ACCR109"
         Call DefaultHeaderReportType3
         
         fraCondition.Visible = True
         fraACCR109.Visible = True
         fraHRptType3.Visible = True
         Call SetPostion(fraACCR109)
         Call SetFramePos(fraHRptType3, fraACCR109)
         mLock.UnlockUI
         txtYearAccr109.SetFocus
              
      Case "ACCR110"
         Call DefaultHeaderReportType3
         
         fraCondition.Visible = True
         fraACCR110.Visible = True
         fraHRptType3.Visible = True
         Call SetPostion(fraACCR110)
         Call SetFramePos(fraHRptType3, fraACCR110)
         mLock.UnlockUI
         txtYearAccr110.SetFocus
         
      Case "ACCR111"
         fraCondition.Visible = True
         fraACCR111.Visible = True
         Call SetPostion(fraACCR111)
         mLock.UnlockUI
         txtYearAccr111.SetFocus
         
      Case "ACCR112"
         Call DefaultHeaderReportType3

         fraCondition.Visible = True
         fraACCR112.Visible = True
         fraHRptType3.Visible = True
         Call SetPostion(fraACCR112)
         Call SetFramePos(fraHRptType3, fraACCR112)
         mLock.UnlockUI
         txtYearAccr112.SetFocus
         
      Case "ACCR113"
         fraCondition.Visible = True
         fraACCR113.Visible = True
         Call SetPostion(fraACCR113)
         
         txtYearAccr113.text = gUser.Default_Budget_Year
         cboMonthAccr113.listindex = -1
         
         mLock.UnlockUI
         If txtYearAccr113.Visible And txtYearAccr113.Enabled Then
            txtYearAccr113.SetFocus
         End If
         
      Case "ACCR114"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
'      Case "ACCR115"
'         fraCondition.Visible = True
'         fraACCR114_121.Visible = True
'         Call SetPostion(fraACCR114_121)
'         mLock.UnlockUI
'         txtYearAccr114_121.SetFocus
         
      Case "ACCR116"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
      Case "ACCR117"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
      Case "ACCR118"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
      Case "ACCR119"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
      Case "ACCR120"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
      Case "ACCR121"
         fraCondition.Visible = True
         fraACCR114_121.Visible = True
         Call SetPostion(fraACCR114_121)
         mLock.UnlockUI
         txtYearAccr114_121.SetFocus
         
      Case "ACCR122"
         fraCondition.Visible = True
         fraACCR122_124.Visible = True
         Call SetPostion(fraACCR122_124)
         Label33.ForeColor = CONST_TEXT_BLACK
         mLock.UnlockUI
         txtYearAccr122_124.SetFocus
         
      Case "ACCR123"
         fraCondition.Visible = True
         fraACCR122_124.Visible = True
         Call SetPostion(fraACCR122_124)
         Label33.ForeColor = CONST_TEXT_BLACK
         mLock.UnlockUI
         txtYearAccr122_124.SetFocus
         
      Case "ACCR124"
         fraCondition.Visible = True
         fraACCR122_124.Visible = True
         Call SetPostion(fraACCR122_124)
         Label33.ForeColor = CONST_TEXT_BLUE
         mLock.UnlockUI
         txtYearAccr122_124.SetFocus
         
      Case "ACCR126"
         fraCondition.Visible = True
         fraACCR126.Visible = True
         Call SetPostion(fraACCR126)
         
         cmdPrint.Enabled = False
         cmdPreview.Caption = "นำลงไฟล์"
         
         Call SetSmartTextBoxProperty(txtBudgetYearR126, TabIndex, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
         Call SetSmartTextBoxProperty(txtSendNoR126, TabIndex, , eNumberOnly, 2)

         txtBudgetYearR126.text = gUser.Default_Budget_Year
         txtSendNoR126.text = ""
         
         mLock.UnlockUI
         If txtBudgetYearR126.Visible And txtBudgetYearR126.Enabled Then
            txtBudgetYearR126.SetFocus
         End If
      
      Case "ACCR127"
         fraCondition.Visible = True
         fraACCR122_124.Visible = True
         Call SetPostion(fraACCR122_124)
         Label33.ForeColor = CONST_TEXT_BLACK
         mLock.UnlockUI
         txtYearAccr122_124.SetFocus
      
      Case "ACCR128", "ACCR129"
         fraCondition.Visible = True
         fraACCR128.Visible = True
         Call SetPostion(fraACCR128)
         mLock.UnlockUI
          txtYearAccr128.SetFocus
      
      Case "ACCR130"
         fraCondition.Visible = True
         fraACCR122_124.Visible = True
         Call SetPostion(fraACCR122_124)
         Label33.ForeColor = CONST_TEXT_BLUE
         mLock.UnlockUI
         txtYearAccr122_124.SetFocus
         
         cmdPrint.Enabled = False
         cmdPreview.Caption = "นำลงไฟล์"
         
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
   
   Call SetCtrlProperty(chkToFile, TabIndex)
   Call SetCtrlProperty(cmdToFile, TabIndex)
   Call SetCtrlProperty(cmdPrint, TabIndex)
   Call SetCtrlProperty(cmdPreview, TabIndex)
   Call SetCtrlProperty(cmdEnd, TabIndex)
      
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

Private Sub SetFramePosition(fra As Frame)
On Error GoTo ErrHandle

   fra.Top = 570
   fra.Left = 150

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFramePosition")
   Err.Raise gErrhandler.LastErrNo, "SetFramePosition", gErrhandler.LastErrMsg
End Sub

Private Function ProcessReport() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim ORG_ID As Long
Dim Accr103month As String
Dim Accr104month As String
Dim Accr109month As String
Dim Accr112month As String
Dim Accr113month As String
Dim Accr122_124month As String
   ProcessReport = False
   Load frmPreview

   Select Case mCurent_key_Report 'treeReport.SelectedItem.Key
'************************  EMSF101  ******************************************


'************************  EMSR101  ******************************************

         Case "ACCF101"
            Set rpt = New clsRptACCF101
            Call rpt.AddParam(Unformat_Org(mskOrgCodeF101.text), "ORG_CODE_FR")
            Call rpt.AddParam(Unformat_Org(mskOrgCode2F101.text), "ORG_CODE_TO")
            Call rpt.AddParam(txtYearAccf101.text, "BUDGET_YEAR")
            Call rpt.AddParam(txtSendNoAccf101.text, "SEND_NO")
         
         Case "ACCF102"
            Set rpt = New clsRptACCF102
            Call rpt.AddParam(txtYearAccf102.text, "BUDGET_YEAR")
            Call rpt.AddParam(txtSendNoAccf102.text, "SEND_NO")
            
            Call AddRptParamHeaderType1(rpt)
            Call AddRptParamHeaderType2(rpt)
         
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
         
         Case "ACCR104"
            Set rpt = New clsRptACCR104
            Call rpt.AddParam(mskOrgCodeR104.tag, "ORG_ID")
            Call rpt.AddParam(Unformat_Org(mskOrgCodeR104.text), "ORG_CODE")
            Call rpt.AddParam(txtYearAccr104.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr104, Accr104month)
            Call rpt.AddParam(Accr104month, "BUDGET_MONTH")
         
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
         
            Call AddRptParamHeaderType3(rpt)
         Case "ACCR108"
            Set rpt = New clsRptACCR108
            Call rpt.AddParam(txtYearAccr108.text, "BUDGET_YEAR")
         
         Case "ACCR109"
            Set rpt = New clsRptACCR109
            Call rpt.AddParam(txtYearAccr109.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr109, Accr109month)
            Call rpt.AddParam(Accr109month, "BUDGET_MONTH")
         
            Call AddRptParamHeaderType3(rpt)
         Case "ACCR110"
            Set rpt = New clsRptACCR110
            Call rpt.AddParam(txtYearAccr110.text, "BUDGET_YEAR")
            
            Call AddRptParamHeaderType3(rpt)
         Case "ACCR111"
            Set rpt = New clsRptACCR111
            Call rpt.AddParam(txtYearAccr111.text, "BUDGET_YEAR")
         
         Case "ACCR112"
            Set rpt = New clsRptACCR112
            Call rpt.AddParam(txtYearAccr112.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr112, Accr112month)
            Call rpt.AddParam(Accr112month, "BUDGET_MONTH")
            
            Call AddRptParamHeaderType3(rpt)
         Case "ACCR113"
            Set rpt = New clsRptACCR113
            Call rpt.AddParam(mCurent_key_Report, "SCREEN_ID")
            Call rpt.AddParam(txtYearAccr113.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr113, Accr113month)
            Call rpt.AddParam(Accr113month, "BUDGET_MONTH")
            Call rpt.AddParam(CStr(IIf(chkAccr113.value = CHECKED, "P", "S")), "COND_TYPE")
         
         Case "ACCR114"
            Set rpt = New clsRptACCR114_121
            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
            Call rpt.AddParam("114", "SERVICE")
         
'         Case "ACCR115"
'            Set rpt = New clsRptACCR114_121
'            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
'            Call rpt.AddParam("115", "SERVICE")
         
         Case "ACCR116"
            Set rpt = New clsRptACCR114_121
            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
            Call rpt.AddParam("116", "SERVICE")
         
         Case "ACCR117"
            Set rpt = New clsRptACCR114_121
            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
            Call rpt.AddParam("117", "SERVICE")
         
         Case "ACCR118"
            Set rpt = New clsRptACCR114_121
            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
            Call rpt.AddParam("118", "SERVICE")
         
         Case "ACCR119"
            Set rpt = New clsRptACCR114_121
            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
            Call rpt.AddParam("119", "SERVICE")
         
         Case "ACCR120"
            Set rpt = New clsRptACCR114_121
            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
            Call rpt.AddParam("120", "SERVICE")
         
         Case "ACCR121"
            Set rpt = New clsRptACCR114_121
            Call rpt.AddParam(txtYearAccr114_121.text, "BUDGET_YEAR")
            Call rpt.AddParam("121", "SERVICE")
            
         Case "ACCR122"
            Set rpt = New clsRptACCR122_124
            Call rpt.AddParam(txtYearAccr122_124.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr122_124, Accr122_124month)
            Call rpt.AddParam(Accr122_124month, "BUDGET_MONTH")
            Call rpt.AddParam("122", "SERVICE")
         
         Case "ACCR123"
            Set rpt = New clsRptACCR122_124
            Call rpt.AddParam(txtYearAccr122_124.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr122_124, Accr122_124month)
            Call rpt.AddParam(Accr122_124month, "BUDGET_MONTH")
            Call rpt.AddParam("123", "SERVICE")
         
         Case "ACCR124"
            Set rpt = New clsRptACCR122_124
            Call rpt.AddParam(txtYearAccr122_124.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr122_124, Accr122_124month)
            Call rpt.AddParam(Accr122_124month, "BUDGET_MONTH")
            Call rpt.AddParam("124", "SERVICE")
         
         Case "ACCR126"
            Set rpt = New clsRptACCR126
            Call rpt.AddParam(txtBudgetYearR126.text, "BUDGET_YEAR")
            Call rpt.AddParam(txtSendNoR126.text, "SEND_NO")
            Call rpt.AddParam("", "COND_TYPE")
         
         Case "ACCR127"
            Set rpt = New clsRptACCR127
            Call rpt.AddParam(txtYearAccr122_124.text, "BUDGET_YEAR")
            If Trim$(cboMonthAccr122_124.text) <> "" Then
               Call GetIndexOfCboBudgetMonth(cboMonthAccr122_124, Accr122_124month)
            End If
            Call rpt.AddParam(Accr122_124month, "BUDGET_MONTH")
            Call rpt.AddParam("A", "COND_TYPE")
         Case "ACCR128"
            Set rpt = New clsRptACCR128
            Call rpt.AddParam(txtYearAccr128.text, "BUDGET_YEAR")
            Call rpt.AddParam(mskDateAccr128.text, "END_COND_DATE")
         Case "ACCR129"
            Set rpt = New clsRptACCR129
            Call rpt.AddParam(txtYearAccr128.text, "BUDGET_YEAR")
            Call rpt.AddParam(mskDateAccr128.text, "END_COND_DATE")
         Case "ACCR130"
            Set rpt = New clsRptACCR130
            Call rpt.AddParam(txtYearAccr122_124.text, "BUDGET_YEAR")
            Call GetIndexOfCboBudgetMonth(cboMonthAccr122_124, Accr122_124month)
            Call rpt.AddParam(Accr122_124month, "BUDGET_MONTH")
         
   End Select

   ProcessReport = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

Private Function Validate_Year(pData As String) As Boolean
On Error GoTo ErrHandle

   Validate_Year = False

   If Not IsNumeric(pData) Or Len(pData) <> 4 Or Val(pData) < 2400 Then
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
   txtOrgNameR101.text = cls.Org_name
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
   txtOrgNameR102.text = cls.Org_name
   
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
   txtOrgNameR103.text = cls.Org_name
   mskOrgCodeR103.tag = gUser.ORG_ID
   
   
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
   txtOrgNameR104.text = cls.Org_name
   mskOrgCodeR104.tag = gUser.ORG_ID
   
   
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
   txtOrgName2R101.text = cls.Org_name
   mskOrgCode2R101.tag = gUser.ORG_ID
   
   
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
   txtOrgName2R106.text = cls.Org_name
   mskOrgCode2R106.tag = gUser.ORG_ID
   
   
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
   txtOrgNameR106.text = cls.Org_name
   mskOrgCodeR106.tag = gUser.ORG_ID
   
   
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
   txtOrgName2R105.text = cls.Org_name
   mskOrgCode2R105.tag = gUser.ORG_ID
   
   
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
   txtOrgNameR105.text = cls.Org_name
   mskOrgCodeR105.tag = gUser.ORG_ID
   
   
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
   txtOrgName2R102.text = cls.Org_name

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

Private Sub txtYearAccr128_Change()
On Error GoTo ErrHandle

    mskDateAccr128.text = gConstMskDate
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr128_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccr128_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYearAccr128)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccr128_GotFocus")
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
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
      
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)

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
         GetFormConfigValue = mFCCArray.DATA(mFCCArray.FindPattern(COL.C_CONFIG_NAME, pConfigName), COL.C_CONFIG_VALUE)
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
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D1.Caption & " " & lblHT2D1Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D1Name.Enabled Then txtHT2D1Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D1Code.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D1.Caption & " " & lblHT2D1Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D1Code.Enabled Then txtHT2D1Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D1Area.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D1.Caption & " " & lblHT2D1Area.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D1Area.Enabled Then txtHT2D1Area.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHT2D2Name.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D2.Caption & " " & lblHT2D2Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D2Name.Enabled Then txtHT2D2Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D2Code.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D2.Caption & " " & lblHT2D2Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D2Code.Enabled Then txtHT2D2Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D2Area.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D2.Caption & " " & lblHT2D2Area.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D2Area.Enabled Then txtHT2D2Area.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHT2D3Name.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D3.Caption & " " & lblHT2D3Name.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D3Name.Enabled Then txtHT2D3Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D3Code.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D3.Caption & " " & lblHT2D3Code.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtHT2D3Code.Enabled Then txtHT2D3Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtHT2D3Area.text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, fraHRtpType2D3.Caption & " " & lblHT2D3Area.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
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
