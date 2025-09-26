VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS247 
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "214"
   ClientHeight    =   9165
   ClientLeft      =   0
   ClientTop       =   -105
   ClientWidth     =   12360
   Enabled         =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9165
   ScaleWidth      =   12360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   7155
      TabIndex        =   176
      Top             =   6600
      Width           =   1455
   End
   Begin VB.CommandButton cmdExp215_216 
      Caption         =   "นำลง File"
      Height          =   375
      Left            =   7155
      TabIndex        =   324
      Top             =   6600
      Width           =   1454
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   30
      TabIndex        =   183
      Top             =   6480
      Width           =   6645
      Begin EMS.SmartTextBox txtTofile 
         Height          =   315
         Left            =   1140
         TabIndex        =   249
         Top             =   180
         Width           =   4935
         _ExtentX        =   8705
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   6120
         TabIndex        =   175
         Top             =   150
         Width           =   435
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   174
         Top             =   210
         Width           =   1095
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "กลับสู่เมนูก่อนหน้า"
      Height          =   375
      Left            =   10140
      TabIndex        =   178
      Top             =   6600
      Width           =   1455
   End
   Begin VB.CommandButton cmdPreview 
      Caption         =   "ตัวอย่างก่อนพิมพ์"
      Height          =   375
      Left            =   8640
      TabIndex        =   177
      Top             =   6600
      Width           =   1455
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   30
      TabIndex        =   179
      Top             =   -60
      Width           =   11685
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   6075
         Left            =   90
         TabIndex        =   182
         Top             =   210
         Width           =   5655
         Begin MSComctlLib.TreeView treeReport 
            Height          =   6105
            Left            =   0
            TabIndex        =   0
            Top             =   0
            Width           =   5655
            _ExtentX        =   9975
            _ExtentY        =   10769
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
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   6135
         Left            =   5580
         TabIndex        =   180
         Top             =   180
         Width           =   6015
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เงื่อนไขการออกรายงาน"
            Height          =   5360
            Left            =   240
            TabIndex        =   181
            Top             =   800
            Width           =   5745
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFFFC0&
               Caption         =   "R204-205"
               Height          =   1200
               Index           =   3
               Left            =   4320
               TabIndex        =   199
               Top             =   360
               Width           =   1335
               Begin VB.CheckBox chkSummary 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "แสดงข้อมูลแบบสรุป"
                  Height          =   315
                  Left            =   3360
                  TabIndex        =   106
                  Top             =   780
                  Width           =   1815
               End
               Begin EMS.SmartTextBox txtJrBgYear 
                  Height          =   315
                  Index           =   1
                  Left            =   1710
                  TabIndex        =   124
                  Top             =   4140
                  Width           =   615
                  _ExtentX        =   1085
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
                  InputStyle      =   1
                  MaxValue        =   2575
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
               Begin VB.ComboBox cboOrgTask 
                  Height          =   315
                  Index           =   0
                  Left            =   1470
                  Style           =   2  'Dropdown List
                  TabIndex        =   105
                  Top             =   780
                  Width           =   1380
               End
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   1
                  Left            =   3360
                  TabIndex        =   119
                  Top             =   3300
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   4
                  Left            =   1470
                  Style           =   2  'Dropdown List
                  TabIndex        =   118
                  Top             =   3300
                  Width           =   1635
               End
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   0
                  Left            =   3360
                  TabIndex        =   117
                  Top             =   2940
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   3
                  Left            =   1470
                  Style           =   2  'Dropdown List
                  TabIndex        =   116
                  Top             =   2940
                  Width           =   1635
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   18
                  Left            =   2550
                  TabIndex        =   126
                  TabStop         =   0   'False
                  Top             =   1500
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   17
                  Left            =   2550
                  TabIndex        =   125
                  TabStop         =   0   'False
                  Top             =   1140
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   18
                  Left            =   2160
                  TabIndex        =   110
                  Top             =   1500
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   17
                  Left            =   2160
                  TabIndex        =   108
                  Top             =   1140
                  Width           =   375
               End
               Begin VB.ComboBox cboType 
                  Height          =   315
                  Index           =   1
                  Left            =   1470
                  Style           =   2  'Dropdown List
                  TabIndex        =   111
                  Top             =   1860
                  Width           =   1905
               End
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   3
                  Left            =   1470
                  TabIndex        =   112
                  Top             =   2220
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtYear205 
                  Height          =   315
                  Left            =   1950
                  TabIndex        =   104
                  Top             =   420
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   4
                  Left            =   2550
                  TabIndex        =   128
                  TabStop         =   0   'False
                  Top             =   2580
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   3
                  Left            =   2550
                  TabIndex        =   127
                  TabStop         =   0   'False
                  Top             =   2220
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
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   3
                  Left            =   4710
                  Style           =   1  'Graphical
                  TabIndex        =   123
                  Top             =   3720
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   2
                  Left            =   2835
                  Style           =   1  'Graphical
                  TabIndex        =   121
                  Top             =   3720
                  Width           =   375
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   4
                  Left            =   2160
                  TabIndex        =   115
                  Top             =   2580
                  Width           =   375
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   3
                  Left            =   2160
                  TabIndex        =   113
                  Top             =   2220
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   315
                  Index           =   2
                  Left            =   1710
                  TabIndex        =   120
                  Top             =   3720
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   315
                  Index           =   3
                  Left            =   3600
                  TabIndex        =   122
                  Top             =   3720
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   4
                  Left            =   1470
                  TabIndex        =   114
                  Top             =   2580
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   17
                  Left            =   1470
                  TabIndex        =   107
                  Top             =   1140
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   18
                  Left            =   1470
                  TabIndex        =   109
                  Top             =   1500
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.Label lblJrBgYear 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณที่ลงบัญชี"
                  Height          =   195
                  Left            =   90
                  TabIndex        =   385
                  Top             =   4200
                  Width           =   1575
               End
               Begin VB.Label Label73 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทงาน"
                  Height          =   195
                  Index           =   0
                  Left            =   600
                  TabIndex        =   335
                  Top             =   840
                  Width           =   825
               End
               Begin VB.Label Label72 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Left            =   3180
                  TabIndex        =   334
                  Top             =   3360
                  Width           =   105
               End
               Begin VB.Label Label71 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   930
                  TabIndex        =   333
                  Top             =   3360
                  Width           =   495
               End
               Begin VB.Label Label70 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Left            =   3180
                  TabIndex        =   332
                  Top             =   3000
                  Width           =   105
               End
               Begin VB.Label Label69 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าประจำเดือน"
                  Height          =   195
                  Left            =   150
                  TabIndex        =   331
                  Top             =   3000
                  Width           =   1275
               End
               Begin VB.Label Label68 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Index           =   0
                  Left            =   480
                  TabIndex        =   330
                  Top             =   1560
                  Width           =   945
               End
               Begin VB.Label Label67 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
                  Height          =   195
                  Index           =   0
                  Left            =   240
                  TabIndex        =   329
                  Top             =   1200
                  Width           =   1185
               End
               Begin VB.Label Label47 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  Height          =   195
                  Left            =   510
                  TabIndex        =   231
                  Top             =   1920
                  Width           =   915
               End
               Begin VB.Label Label46 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าประจำปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   165
                  TabIndex        =   230
                  Top             =   480
                  Width           =   1740
               End
               Begin VB.Label Label14 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   3300
                  TabIndex        =   203
                  Top             =   3780
                  Width           =   180
               End
               Begin VB.Label lblDate 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่ได้รับค่าเช่าจาก ส่วนวิชาการ "
                  Height          =   390
                  Left            =   150
                  TabIndex        =   202
                  Top             =   3720
                  Width           =   1515
                  WordWrap        =   -1  'True
               End
               Begin VB.Label Label11 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1245
                  TabIndex        =   201
                  Top             =   2640
                  Width           =   180
               End
               Begin VB.Label Label13 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1065
                  TabIndex        =   200
                  Top             =   2280
                  Width           =   360
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0E0FF&
               Caption         =   "R207-208-218-220"
               Height          =   1110
               Index           =   5
               Left            =   1480
               TabIndex        =   204
               Top             =   1600
               Width           =   1520
               Begin VB.ComboBox cboBgYearType 
                  Height          =   315
                  Left            =   1785
                  Style           =   2  'Dropdown List
                  TabIndex        =   60
                  Top             =   300
                  Width           =   2340
               End
               Begin EMS.SmartTextBox txtRecBgYear 
                  Height          =   315
                  Index           =   2
                  Left            =   4770
                  TabIndex        =   62
                  Top             =   690
                  Width           =   645
                  _ExtentX        =   1138
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
                  InputStyle      =   1
                  MaxValue        =   2575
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
               Begin VB.ComboBox cboDateType 
                  Height          =   315
                  Left            =   1560
                  Style           =   2  'Dropdown List
                  TabIndex        =   74
                  Top             =   3225
                  Width           =   2220
               End
               Begin VB.ComboBox cboRevenueType 
                  Height          =   315
                  Left            =   1560
                  Style           =   2  'Dropdown List
                  TabIndex        =   73
                  Top             =   2880
                  Width           =   3900
               End
               Begin VB.ComboBox cboDocStatus 
                  Height          =   315
                  Left            =   1560
                  Style           =   2  'Dropdown List
                  TabIndex        =   72
                  Top             =   2520
                  Width           =   3900
               End
               Begin VB.ComboBox cboRepatriateType 
                  Height          =   315
                  Left            =   1560
                  Style           =   2  'Dropdown List
                  TabIndex        =   71
                  Top             =   2160
                  Width           =   3900
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   6
                  Left            =   4440
                  Style           =   1  'Graphical
                  TabIndex        =   70
                  Top             =   1770
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   5
                  Left            =   2145
                  Style           =   1  'Graphical
                  TabIndex        =   68
                  Top             =   1770
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   2
                  Left            =   2100
                  TabIndex        =   76
                  TabStop         =   0   'False
                  Top             =   1410
                  Width           =   3315
                  _ExtentX        =   5847
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   1
                  Left            =   2100
                  TabIndex        =   75
                  TabStop         =   0   'False
                  Top             =   1050
                  Width           =   3315
                  _ExtentX        =   5847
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
               Begin EMS.SmartTextBox txtYear207 
                  Height          =   315
                  Left            =   1785
                  TabIndex        =   61
                  Top             =   690
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   2
                  Left            =   1710
                  TabIndex        =   66
                  Top             =   1410
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   1
                  Left            =   1710
                  TabIndex        =   64
                  Top             =   1050
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   1
                  Left            =   1020
                  TabIndex        =   63
                  Top             =   1050
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   2
                  Left            =   1020
                  TabIndex        =   65
                  Top             =   1410
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   5
                  Left            =   1020
                  TabIndex        =   67
                  Top             =   1770
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   6
                  Left            =   3330
                  TabIndex        =   69
                  Top             =   1770
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin VB.Label lblBgYearType 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   330
                  TabIndex        =   406
                  Top             =   360
                  Width           =   1425
               End
               Begin VB.Label Label97 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
                  Height          =   195
                  Left            =   2490
                  TabIndex        =   386
                  Top             =   750
                  Width           =   2205
               End
               Begin VB.Label Label80 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "แสดงข้อมูลตาม"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   480
                  TabIndex        =   381
                  Top             =   3285
                  Width           =   1050
               End
               Begin VB.Label lblType 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทรายรับ"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   510
                  TabIndex        =   376
                  Top             =   2940
                  Width           =   1020
               End
               Begin VB.Label lblDocStatus 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "สถานะเอกสาร"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   540
                  TabIndex        =   375
                  Top             =   2580
                  Width           =   990
               End
               Begin VB.Label lblRepatriateType 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทการนำส่งคืน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   374
                  Top             =   2220
                  Width           =   1410
               End
               Begin VB.Label Label19 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   75
                  TabIndex        =   209
                  Top             =   1470
                  Width           =   915
               End
               Begin VB.Label Label15 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3105
                  TabIndex        =   208
                  Top             =   1830
                  Width           =   180
               End
               Begin VB.Label Label18 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ขายประจำปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   180
                  TabIndex        =   207
                  Top             =   750
                  Width           =   1575
               End
               Begin VB.Label Label17 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   206
                  Top             =   1110
                  Width           =   690
               End
               Begin VB.Label Label16 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   675
                  TabIndex        =   205
                  Top             =   1830
                  Width           =   315
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0FF&
               Caption         =   "R219"
               Height          =   1200
               Index           =   13
               Left            =   1530
               TabIndex        =   362
               Top             =   4090
               Width           =   1335
               Begin EMS.ComboSelect cboCreditorName 
                  Height          =   315
                  Left            =   1020
                  TabIndex        =   314
                  Top             =   2115
                  Width           =   4065
                  _ExtentX        =   7170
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
               Begin VB.ComboBox cboStatus219 
                  Height          =   315
                  Left            =   1020
                  TabIndex        =   315
                  Text            =   "cboStatus"
                  Top             =   2470
                  Width           =   1935
               End
               Begin VB.ComboBox cboBailType219 
                  Height          =   315
                  Left            =   1020
                  TabIndex        =   313
                  Text            =   "cboBailType219"
                  Top             =   1750
                  Width           =   4065
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   24
                  Left            =   2100
                  TabIndex        =   317
                  TabStop         =   0   'False
                  Top             =   1050
                  Width           =   2955
                  _ExtentX        =   5212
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   23
                  Left            =   2100
                  TabIndex        =   316
                  TabStop         =   0   'False
                  Top             =   690
                  Width           =   2955
                  _ExtentX        =   5212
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   24
                  Left            =   1710
                  TabIndex        =   308
                  Top             =   1050
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   23
                  Left            =   1710
                  TabIndex        =   306
                  Top             =   690
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   15
                  Left            =   4440
                  Style           =   1  'Graphical
                  TabIndex        =   312
                  Top             =   1410
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   14
                  Left            =   2145
                  Style           =   1  'Graphical
                  TabIndex        =   310
                  Top             =   1410
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear219 
                  Height          =   315
                  Left            =   1020
                  TabIndex        =   304
                  Top             =   330
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   23
                  Left            =   1020
                  TabIndex        =   305
                  Top             =   690
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   24
                  Left            =   1020
                  TabIndex        =   307
                  Top             =   1050
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   14
                  Left            =   1020
                  TabIndex        =   309
                  Top             =   1410
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   15
                  Left            =   3330
                  TabIndex        =   311
                  Top             =   1410
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin VB.Label lblStatus219 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "สถานะ"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   490
                  TabIndex        =   370
                  Top             =   2530
                  Width           =   465
               End
               Begin VB.Label txtName 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชื่อเจ้าหนี้"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   325
                  TabIndex        =   369
                  Top             =   2180
                  Width           =   660
               End
               Begin VB.Label lblType219 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภท"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   380
                  TabIndex        =   368
                  Top             =   1810
                  Width           =   615
               End
               Begin VB.Label lblDateTo219 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3105
                  TabIndex        =   367
                  Top             =   1463
                  Width           =   180
               End
               Begin VB.Label lblDateFr 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   675
                  TabIndex        =   366
                  Top             =   1463
                  Width           =   315
               End
               Begin VB.Label lblOrgTo219 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   75
                  TabIndex        =   365
                  Top             =   1110
                  Width           =   915
               End
               Begin VB.Label lblOrgFr219 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   364
                  Top             =   750
                  Width           =   690
               End
               Begin VB.Label lblYear219 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   363
                  Top             =   390
                  Width           =   870
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0FFC0&
               Caption         =   "R222"
               Height          =   1200
               Index           =   14
               Left            =   2930
               TabIndex        =   390
               Top             =   4090
               Width           =   1335
               Begin VB.ComboBox cboDataGroup 
                  Height          =   315
                  Left            =   1065
                  Style           =   2  'Dropdown List
                  TabIndex        =   400
                  Top             =   1350
                  Width           =   2220
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   26
                  Left            =   1770
                  TabIndex        =   397
                  Top             =   630
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   27
                  Left            =   1770
                  TabIndex        =   399
                  Top             =   990
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   20
                  Left            =   4350
                  Style           =   1  'Graphical
                  TabIndex        =   395
                  Top             =   270
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   27
                  Left            =   2160
                  TabIndex        =   391
                  TabStop         =   0   'False
                  Top             =   990
                  Width           =   3315
                  _ExtentX        =   5847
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   26
                  Left            =   2160
                  TabIndex        =   392
                  TabStop         =   0   'False
                  Top             =   630
                  Width           =   3315
                  _ExtentX        =   5847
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
               Begin EMS.SmartTextBox txtYear222 
                  Height          =   315
                  Left            =   1065
                  TabIndex        =   393
                  Top             =   270
                  Width           =   675
                  _ExtentX        =   1191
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   315
                  Index           =   20
                  Left            =   3225
                  TabIndex        =   394
                  Top             =   270
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   26
                  Left            =   1065
                  TabIndex        =   396
                  Top             =   630
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   27
                  Left            =   1065
                  TabIndex        =   398
                  Top             =   990
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.Label lblDataGroup 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภท"
                  Height          =   195
                  Index           =   2
                  Left            =   435
                  TabIndex        =   405
                  Top             =   1410
                  Width           =   555
               End
               Begin VB.Label lblOrg222Fr 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   404
                  Top             =   690
                  Width           =   690
               End
               Begin VB.Label lblYear222 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   403
                  Top             =   330
                  Width           =   870
               End
               Begin VB.Label lblOrg222To 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   810
                  TabIndex        =   402
                  Top             =   1050
                  Width           =   180
               End
               Begin VB.Label lblDate222 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "สิ้นสุด ณ วันที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   2205
                  TabIndex        =   401
                  Top             =   330
                  Width           =   945
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0C0&
               Caption         =   "R215, R216"
               Height          =   1200
               Index           =   12
               Left            =   120
               TabIndex        =   276
               Top             =   4090
               Width           =   1335
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   16
                  Left            =   2625
                  Style           =   1  'Graphical
                  TabIndex        =   297
                  Top             =   3960
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   17
                  Left            =   4815
                  Style           =   1  'Graphical
                  TabIndex        =   299
                  Top             =   3960
                  Width           =   375
               End
               Begin VB.ComboBox cboRentMMType 
                  Height          =   315
                  Left            =   2190
                  TabIndex        =   291
                  Text            =   "cboRentMMType"
                  Top             =   2850
                  Width           =   3210
               End
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   10
                  Left            =   2580
                  TabIndex        =   303
                  TabStop         =   0   'False
                  Top             =   2475
                  Width           =   2805
                  _ExtentX        =   4948
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   9
                  Left            =   2580
                  TabIndex        =   302
                  TabStop         =   0   'False
                  Top             =   2100
                  Width           =   2805
                  _ExtentX        =   4948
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   10
                  Left            =   1500
                  TabIndex        =   289
                  Top             =   2475
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   9
                  Left            =   1500
                  TabIndex        =   287
                  Top             =   2100
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   9
                  Left            =   2190
                  TabIndex        =   288
                  Top             =   2100
                  Width           =   375
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   10
                  Left            =   2190
                  TabIndex        =   290
                  Top             =   2475
                  Width           =   375
               End
               Begin VB.ComboBox cboType 
                  Height          =   315
                  Index           =   5
                  Left            =   1500
                  Style           =   2  'Dropdown List
                  TabIndex        =   286
                  Top             =   1740
                  Width           =   2325
               End
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   5
                  Left            =   3690
                  TabIndex        =   295
                  Top             =   3570
                  Width           =   705
                  _ExtentX        =   1244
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
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   4
                  Left            =   3690
                  TabIndex        =   293
                  Top             =   3210
                  Width           =   705
                  _ExtentX        =   1244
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
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   8
                  Left            =   1500
                  Style           =   2  'Dropdown List
                  TabIndex        =   294
                  Top             =   3570
                  Width           =   1635
               End
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   7
                  Left            =   1500
                  Style           =   2  'Dropdown List
                  TabIndex        =   292
                  Top             =   3210
                  Width           =   1635
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   14
                  Left            =   2580
                  TabIndex        =   301
                  TabStop         =   0   'False
                  Top             =   1380
                  Width           =   2805
                  _ExtentX        =   4948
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   14
                  Left            =   2190
                  TabIndex        =   285
                  Top             =   1380
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   13
                  Left            =   2580
                  TabIndex        =   300
                  TabStop         =   0   'False
                  Top             =   930
                  Width           =   2805
                  _ExtentX        =   4948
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   13
                  Left            =   2190
                  TabIndex        =   283
                  Top             =   930
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   11
                  Left            =   4500
                  Style           =   1  'Graphical
                  TabIndex        =   281
                  Top             =   570
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   10
                  Left            =   2595
                  Style           =   1  'Graphical
                  TabIndex        =   279
                  Top             =   570
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear215 
                  Height          =   315
                  Left            =   1500
                  TabIndex        =   277
                  Top             =   210
                  Width           =   705
                  _ExtentX        =   1244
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   10
                  Left            =   1500
                  TabIndex        =   278
                  Top             =   570
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   11
                  Left            =   3375
                  TabIndex        =   280
                  Top             =   570
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   13
                  Left            =   1500
                  TabIndex        =   282
                  Top             =   930
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   14
                  Left            =   1500
                  TabIndex        =   284
                  Top             =   1380
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   16
                  Left            =   1500
                  TabIndex        =   296
                  Top             =   3960
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   17
                  Left            =   3690
                  TabIndex        =   298
                  Top             =   3960
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin VB.Label lblDocDateFr 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่หนังสือ"
                  Height          =   195
                  Left            =   540
                  TabIndex        =   373
                  Top             =   4020
                  Width           =   915
               End
               Begin VB.Label lblDocDateTo 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3465
                  TabIndex        =   372
                  Top             =   4020
                  Width           =   180
               End
               Begin VB.Label labRentMonthType 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทค่าเช่าประจำเดือน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   240
                  TabIndex        =   361
                  Top             =   2910
                  Width           =   1845
               End
               Begin VB.Label Label84 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1095
                  TabIndex        =   349
                  Top             =   2160
                  Width           =   360
               End
               Begin VB.Label Label83 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1275
                  TabIndex        =   348
                  Top             =   2535
                  Width           =   180
               End
               Begin VB.Label Label82 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   540
                  TabIndex        =   347
                  Top             =   1800
                  Width           =   915
               End
               Begin VB.Label labYear215 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Index           =   1
                  Left            =   3240
                  TabIndex        =   346
                  Top             =   3630
                  Width           =   405
               End
               Begin VB.Label labMonth215 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Index           =   1
                  Left            =   960
                  TabIndex        =   345
                  Top             =   3630
                  Width           =   495
               End
               Begin VB.Label labYear215 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Index           =   0
                  Left            =   3360
                  TabIndex        =   344
                  Top             =   3270
                  Width           =   285
               End
               Begin VB.Label labMonth215 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "เดือน"
                  Height          =   195
                  Index           =   0
                  Left            =   180
                  TabIndex        =   343
                  Top             =   3270
                  Width           =   1275
               End
               Begin VB.Label Label64 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   780
                  TabIndex        =   323
                  Top             =   1440
                  Width           =   675
               End
               Begin VB.Label Label63 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ต้นสังกัด (Pool)"
                  Height          =   195
                  Left            =   360
                  TabIndex        =   322
                  Top             =   1170
                  Width           =   1095
               End
               Begin VB.Label Label62 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
                  Height          =   195
                  Left            =   390
                  TabIndex        =   321
                  Top             =   930
                  Width           =   1065
               End
               Begin VB.Label Label61 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3120
                  TabIndex        =   320
                  Top             =   623
                  Width           =   180
               End
               Begin VB.Label Label60 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่รับเงิน"
                  Height          =   195
                  Left            =   540
                  TabIndex        =   319
                  Top             =   623
                  Width           =   915
               End
               Begin VB.Label lblYear215 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   150
                  TabIndex        =   318
                  Top             =   240
                  Width           =   1305
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFFFC0&
               Caption         =   "R214"
               Height          =   1200
               Index           =   11
               Left            =   4320
               TabIndex        =   257
               Top             =   2850
               Width           =   1335
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   19
                  Left            =   2415
                  Style           =   1  'Graphical
                  TabIndex        =   268
                  Top             =   2610
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   18
                  Left            =   4320
                  Style           =   1  'Graphical
                  TabIndex        =   270
                  Top             =   2610
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   25
                  Left            =   1980
                  TabIndex        =   263
                  Top             =   1110
                  Width           =   375
               End
               Begin VB.ComboBox cboBailStatus 
                  Height          =   315
                  Left            =   1290
                  TabIndex        =   266
                  Text            =   "Combo1"
                  Top             =   2240
                  Width           =   1815
               End
               Begin EMS.SmartTextBox txtBailDocNo 
                  Height          =   315
                  Left            =   1290
                  TabIndex        =   265
                  Top             =   1860
                  Width           =   2535
                  _ExtentX        =   4471
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.ComboBox cboBailType 
                  Height          =   315
                  Left            =   1290
                  TabIndex        =   264
                  Text            =   "cboBailType"
                  Top             =   1480
                  Width           =   3880
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   12
                  Left            =   2370
                  TabIndex        =   272
                  TabStop         =   0   'False
                  Top             =   750
                  Width           =   2775
                  _ExtentX        =   4895
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   12
                  Left            =   1980
                  TabIndex        =   261
                  Top             =   750
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtBgYear214 
                  Height          =   315
                  Left            =   1770
                  TabIndex        =   259
                  Top             =   360
                  Width           =   705
                  _ExtentX        =   1244
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
                  MaxValue        =   2575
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   12
                  Left            =   1290
                  TabIndex        =   260
                  Top             =   750
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   25
                  Left            =   1290
                  TabIndex        =   262
                  Top             =   1110
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   25
                  Left            =   2370
                  TabIndex        =   377
                  TabStop         =   0   'False
                  Top             =   1110
                  Width           =   2775
                  _ExtentX        =   4895
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   18
                  Left            =   1290
                  TabIndex        =   267
                  Top             =   2610
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   19
                  Left            =   3195
                  TabIndex        =   269
                  Top             =   2610
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label79 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่รับเงิน"
                  Height          =   195
                  Left            =   330
                  TabIndex        =   380
                  Top             =   2663
                  Width           =   915
               End
               Begin VB.Label Label78 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   2940
                  TabIndex        =   379
                  Top             =   2663
                  Width           =   180
               End
               Begin VB.Label Label30 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   750
                  TabIndex        =   378
                  Top             =   1200
                  Width           =   495
               End
               Begin VB.Label Label59 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "สถานะ"
                  Height          =   195
                  Left            =   570
                  TabIndex        =   275
                  Top             =   2300
                  Width           =   675
               End
               Begin VB.Label Label58 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ใบประกาศเลขที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   274
                  Top             =   1920
                  Width           =   1185
               End
               Begin VB.Label Label57 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภท"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   480
                  TabIndex        =   273
                  Top             =   1540
                  Width           =   765
               End
               Begin VB.Label Label56 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   240
                  TabIndex        =   271
                  Top             =   810
                  Width           =   1005
               End
               Begin VB.Label Label55 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณที่รับเงิน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   170
                  TabIndex        =   258
                  Top             =   420
                  Width           =   1530
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0FFC0&
               Caption         =   "R213"
               Height          =   1200
               Index           =   10
               Left            =   2930
               TabIndex        =   250
               Top             =   2850
               Width           =   1335
               Begin VB.CommandButton cmdDetailToFile 
                  Caption         =   "นำลงไฟล์ข้อมูลแบบละเอียด"
                  Height          =   345
                  Left            =   1230
                  TabIndex        =   11
                  Top             =   2340
                  Width           =   2325
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   9
                  Left            =   4290
                  Style           =   1  'Graphical
                  TabIndex        =   10
                  Top             =   1890
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   8
                  Left            =   2370
                  Style           =   1  'Graphical
                  TabIndex        =   8
                  Top             =   1890
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   8
                  Left            =   2310
                  TabIndex        =   13
                  TabStop         =   0   'False
                  Top             =   1500
                  Width           =   2835
                  _ExtentX        =   5001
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   8
                  Left            =   1230
                  TabIndex        =   5
                  Top             =   1500
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   8
                  Left            =   1920
                  TabIndex        =   6
                  Top             =   1500
                  Width           =   375
               End
               Begin VB.ComboBox cboType 
                  Height          =   315
                  Index           =   4
                  Left            =   1230
                  Style           =   2  'Dropdown List
                  TabIndex        =   4
                  Top             =   1110
                  Width           =   2325
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   11
                  Left            =   2310
                  TabIndex        =   12
                  TabStop         =   0   'False
                  Top             =   720
                  Width           =   2835
                  _ExtentX        =   5001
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   315
                  Index           =   11
                  Left            =   1920
                  TabIndex        =   3
                  Top             =   720
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear213 
                  Height          =   315
                  Left            =   1230
                  TabIndex        =   1
                  Top             =   330
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   11
                  Left            =   1230
                  TabIndex        =   2
                  Top             =   720
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   8
                  Left            =   1230
                  TabIndex        =   7
                  Top             =   1890
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   9
                  Left            =   3150
                  TabIndex        =   9
                  Top             =   1890
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label54 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่เอกสาร"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   315
                  TabIndex        =   255
                  Top             =   1890
                  Width           =   840
               End
               Begin VB.Label Label53 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   2925
                  TabIndex        =   256
                  Top             =   1890
                  Width           =   180
               End
               Begin VB.Label Label52 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   795
                  TabIndex        =   254
                  Top             =   1500
                  Width           =   360
               End
               Begin VB.Label Label51 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  Height          =   195
                  Left            =   240
                  TabIndex        =   253
                  Top             =   1110
                  Width           =   915
               End
               Begin VB.Label Label50 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้ให้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   600
                  TabIndex        =   252
                  Top             =   720
                  Width           =   555
               End
               Begin VB.Label Label12 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   251
                  Top             =   330
                  Width           =   870
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0E0FF&
               Caption         =   "R212"
               Height          =   1200
               Index           =   9
               Left            =   1530
               TabIndex        =   220
               Top             =   2850
               Width           =   1335
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   7
                  Left            =   2580
                  TabIndex        =   37
                  TabStop         =   0   'False
                  Top             =   1830
                  Width           =   2595
                  _ExtentX        =   4577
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
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   7
                  Left            =   2175
                  TabIndex        =   34
                  Top             =   1830
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   7
                  Left            =   1500
                  TabIndex        =   33
                  Top             =   1830
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.ComboBox cboType 
                  Height          =   315
                  Index           =   3
                  Left            =   1500
                  Style           =   2  'Dropdown List
                  TabIndex        =   32
                  Top             =   1470
                  Width           =   2505
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   9
                  Left            =   2580
                  TabIndex        =   35
                  TabStop         =   0   'False
                  Top             =   690
                  Width           =   2565
                  _ExtentX        =   4524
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
               Begin EMS.SmartTextBox txtYear212 
                  Height          =   315
                  Left            =   1500
                  TabIndex        =   27
                  Top             =   300
                  Width           =   615
                  _ExtentX        =   1085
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   10
                  Left            =   2175
                  TabIndex        =   31
                  Top             =   1080
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   9
                  Left            =   2175
                  TabIndex        =   29
                  Top             =   690
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   9
                  Left            =   1500
                  TabIndex        =   28
                  Top             =   690
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   10
                  Left            =   1500
                  TabIndex        =   30
                  Top             =   1080
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   10
                  Left            =   2580
                  TabIndex        =   36
                  TabStop         =   0   'False
                  Top             =   1080
                  Width           =   2565
                  _ExtentX        =   4524
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin VB.Label Label48 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1080
                  TabIndex        =   240
                  Top             =   1830
                  Width           =   360
               End
               Begin VB.Label Label36 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   525
                  TabIndex        =   239
                  Top             =   1530
                  Width           =   915
               End
               Begin VB.Label Label42 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   570
                  TabIndex        =   238
                  Top             =   300
                  Width           =   870
               End
               Begin VB.Label Label37 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   525
                  TabIndex        =   222
                  Top             =   1080
                  Width           =   915
               End
               Begin VB.Label Label35 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ลูกหนี้ของหน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   75
                  TabIndex        =   221
                  Top             =   690
                  Width           =   1365
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "R211, 217"
               Height          =   1200
               Index           =   8
               Left            =   120
               TabIndex        =   215
               Top             =   2850
               Width           =   1335
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   6
                  Left            =   2160
                  TabIndex        =   49
                  TabStop         =   0   'False
                  Top             =   1350
                  Width           =   3315
                  _ExtentX        =   5847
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   5
                  Left            =   2160
                  TabIndex        =   48
                  TabStop         =   0   'False
                  Top             =   990
                  Width           =   3315
                  _ExtentX        =   5847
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
                  Index           =   7
                  Left            =   4230
                  Style           =   1  'Graphical
                  TabIndex        =   43
                  Top             =   630
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear211 
                  Height          =   315
                  Left            =   1820
                  TabIndex        =   38
                  Top             =   270
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   4
                  Left            =   2190
                  Style           =   1  'Graphical
                  TabIndex        =   41
                  Top             =   630
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   6
                  Left            =   1770
                  TabIndex        =   47
                  Top             =   1350
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   5
                  Left            =   1770
                  TabIndex        =   45
                  Top             =   990
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   4
                  Left            =   1065
                  TabIndex        =   40
                  Top             =   630
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   7
                  Left            =   3105
                  TabIndex        =   42
                  Top             =   630
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   5
                  Left            =   1065
                  TabIndex        =   44
                  Top             =   990
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   6
                  Left            =   1065
                  TabIndex        =   46
                  Top             =   1350
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtRecBgYear 
                  Height          =   315
                  Index           =   5
                  Left            =   4890
                  TabIndex        =   39
                  Top             =   270
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.Label lblRecBgYear 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Index           =   4
                  Left            =   2600
                  TabIndex        =   389
                  Top             =   330
                  Width           =   2205
               End
               Begin VB.Label Label41 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   2850
                  TabIndex        =   237
                  Top             =   683
                  Width           =   180
               End
               Begin VB.Label labR211 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่นำส่ง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   315
                  TabIndex        =   219
                  Top             =   683
                  Width           =   675
               End
               Begin VB.Label Label33 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   810
                  TabIndex        =   218
                  Top             =   1410
                  Width           =   180
               End
               Begin VB.Label Label32 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รายรับของปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   160
                  TabIndex        =   217
                  Top             =   330
                  Width           =   1590
               End
               Begin VB.Label Label31 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   216
                  Top             =   1050
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0FFC0&
               Caption         =   "R203"
               Height          =   1200
               Index           =   2
               Left            =   2930
               TabIndex        =   195
               Top             =   360
               Width           =   1335
               Begin EMS.SmartTextBox txtJrBgYear 
                  Height          =   315
                  Index           =   0
                  Left            =   3870
                  TabIndex        =   97
                  Top             =   330
                  Width           =   585
                  _ExtentX        =   1032
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
                  InputStyle      =   1
                  MaxValue        =   2575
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
               Begin VB.ComboBox cboOrderBy 
                  Height          =   315
                  Left            =   1200
                  TabIndex        =   102
                  Text            =   "cboOrderBy"
                  Top             =   1470
                  Width           =   2115
               End
               Begin EMS.SmartTextBox txtYear203 
                  Height          =   315
                  Index           =   1
                  Left            =   3270
                  TabIndex        =   101
                  Top             =   1110
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   0
                  Left            =   2250
                  TabIndex        =   103
                  TabStop         =   0   'False
                  Top             =   720
                  Width           =   3045
                  _ExtentX        =   5371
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   0
                  Left            =   1200
                  TabIndex        =   98
                  Top             =   720
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.ComboBox cboMonth 
                  Height          =   315
                  Index           =   2
                  Left            =   1200
                  Style           =   2  'Dropdown List
                  TabIndex        =   100
                  Top             =   1110
                  Width           =   1815
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   0
                  Left            =   1875
                  TabIndex        =   99
                  Top             =   720
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear203 
                  Height          =   315
                  Index           =   0
                  Left            =   1200
                  TabIndex        =   96
                  Top             =   330
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.Label Label96 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณที่ลงบัญชี"
                  Height          =   195
                  Left            =   2160
                  TabIndex        =   384
                  Top             =   390
                  Width           =   1575
               End
               Begin VB.Label Label85 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "เรียงข้อมูลตาม"
                  Height          =   195
                  Left            =   -30
                  TabIndex        =   350
                  Top             =   1530
                  Width           =   1185
               End
               Begin VB.Label lblYear203 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   229
                  Top             =   390
                  Width           =   870
               End
               Begin VB.Label Label10 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3120
                  TabIndex        =   198
                  Top             =   1170
                  Width           =   105
               End
               Begin VB.Label Label8 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เดือน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   765
                  TabIndex        =   197
                  Top             =   1170
                  Width           =   390
               End
               Begin VB.Label Label9 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   465
                  TabIndex        =   196
                  Top             =   780
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0E0FF&
               Caption         =   "R202"
               Height          =   1200
               Index           =   1
               Left            =   1530
               TabIndex        =   190
               Top             =   360
               Width           =   1335
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   7
                  Left            =   3540
                  TabIndex        =   151
                  Top             =   3870
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   10
                  Left            =   1380
                  Style           =   2  'Dropdown List
                  TabIndex        =   150
                  Top             =   3870
                  Width           =   1635
               End
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   6
                  Left            =   3540
                  TabIndex        =   149
                  Top             =   3510
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   9
                  Left            =   1380
                  Style           =   2  'Dropdown List
                  TabIndex        =   148
                  Top             =   3510
                  Width           =   1635
               End
               Begin VB.ComboBox cboOrgTask 
                  Height          =   315
                  Index           =   2
                  Left            =   1380
                  TabIndex        =   147
                  Text            =   "cboOrgTask"
                  Top             =   3150
                  Width           =   1635
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   13
                  Left            =   4665
                  Style           =   1  'Graphical
                  TabIndex        =   146
                  Top             =   2790
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   12
                  Left            =   2505
                  Style           =   1  'Graphical
                  TabIndex        =   144
                  Top             =   2790
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   11
                  Left            =   2460
                  TabIndex        =   156
                  TabStop         =   0   'False
                  Top             =   2070
                  Width           =   2805
                  _ExtentX        =   4948
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   11
                  Left            =   2070
                  TabIndex        =   138
                  Top             =   2070
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   11
                  Left            =   1380
                  TabIndex        =   137
                  Top             =   2070
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   22
                  Left            =   2460
                  TabIndex        =   154
                  TabStop         =   0   'False
                  Top             =   990
                  Width           =   2805
                  _ExtentX        =   4948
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   22
                  Left            =   2070
                  TabIndex        =   133
                  Top             =   990
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   21
                  Left            =   2460
                  TabIndex        =   153
                  TabStop         =   0   'False
                  Top             =   630
                  Width           =   2805
                  _ExtentX        =   4948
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   21
                  Left            =   2070
                  TabIndex        =   131
                  Top             =   630
                  Width           =   375
               End
               Begin VB.ComboBox cboType202 
                  Height          =   315
                  Left            =   1380
                  Style           =   2  'Dropdown List
                  TabIndex        =   134
                  Top             =   1350
                  Width           =   2175
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   2
                  Left            =   2070
                  TabIndex        =   136
                  Top             =   1710
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   0
                  Left            =   2505
                  Style           =   1  'Graphical
                  TabIndex        =   140
                  Top             =   2430
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   1
                  Left            =   4665
                  Style           =   1  'Graphical
                  TabIndex        =   142
                  Top             =   2430
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   0
                  Left            =   1380
                  TabIndex        =   139
                  Top             =   2430
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   1
                  Left            =   3540
                  TabIndex        =   141
                  Top             =   2430
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtYear202 
                  Height          =   315
                  Left            =   1940
                  TabIndex        =   129
                  Top             =   270
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   2
                  Left            =   1380
                  TabIndex        =   135
                  Top             =   1710
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   2
                  Left            =   2460
                  TabIndex        =   155
                  TabStop         =   0   'False
                  Top             =   1710
                  Width           =   2805
                  _ExtentX        =   4948
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
                  Index           =   21
                  Left            =   1380
                  TabIndex        =   130
                  Top             =   630
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   22
                  Left            =   1380
                  TabIndex        =   132
                  Top             =   990
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   12
                  Left            =   1380
                  TabIndex        =   143
                  Top             =   2790
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   13
                  Left            =   3540
                  TabIndex        =   145
                  Top             =   2790
                  Width           =   1095
                  _ExtentX        =   1931
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  AllowPrompt     =   -1  'True
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtRecBgYear 
                  Height          =   315
                  Index           =   1
                  Left            =   2400
                  TabIndex        =   152
                  Top             =   4230
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.Label lblRecBgYear 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Index           =   1
                  Left            =   120
                  TabIndex        =   383
                  Top             =   4290
                  Width           =   2205
               End
               Begin VB.Label Label95 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Left            =   3195
                  TabIndex        =   360
                  Top             =   3930
                  Width           =   285
               End
               Begin VB.Label Label94 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   840
                  TabIndex        =   359
                  Top             =   3930
                  Width           =   495
               End
               Begin VB.Label Label93 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าประจำเดือน"
                  Height          =   195
                  Left            =   60
                  TabIndex        =   358
                  Top             =   3570
                  Width           =   1275
               End
               Begin VB.Label Label92 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Left            =   3195
                  TabIndex        =   357
                  Top             =   3570
                  Width           =   285
               End
               Begin VB.Label Label91 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทงาน"
                  Height          =   195
                  Left            =   360
                  TabIndex        =   356
                  Top             =   3210
                  Width           =   975
               End
               Begin VB.Label Label90 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   3300
                  TabIndex        =   355
                  Top             =   2850
                  Width           =   180
               End
               Begin VB.Label Label89 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่หนังสือ"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   540
                  TabIndex        =   354
                  Top             =   2835
                  Width           =   795
               End
               Begin VB.Label Label88 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   660
                  TabIndex        =   353
                  Top             =   2130
                  Width           =   675
               End
               Begin VB.Label Label87 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   660
                  TabIndex        =   352
                  Top             =   1050
                  Width           =   675
               End
               Begin VB.Label Label86 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   270
                  TabIndex        =   351
                  Top             =   690
                  Width           =   1065
               End
               Begin VB.Label lblYear 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าประจำปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   1
                  Left            =   170
                  TabIndex        =   228
                  Top             =   330
                  Width           =   1740
               End
               Begin VB.Label Label7 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   420
                  TabIndex        =   194
                  Top             =   1395
                  Width           =   915
               End
               Begin VB.Label Label6 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   975
                  TabIndex        =   193
                  Top             =   1770
                  Width           =   360
               End
               Begin VB.Label lblStartDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่แจ้งหนี้"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   510
                  TabIndex        =   192
                  Top             =   2475
                  Width           =   825
               End
               Begin VB.Label lblEndDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   3300
                  TabIndex        =   191
                  Top             =   2490
                  Width           =   180
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "R201"
               Height          =   1200
               Index           =   0
               Left            =   120
               TabIndex        =   184
               Top             =   360
               Width           =   1335
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   16
                  Left            =   2430
                  TabIndex        =   328
                  TabStop         =   0   'False
                  Top             =   3030
                  Width           =   2865
                  _ExtentX        =   5054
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   16
                  Left            =   2040
                  TabIndex        =   171
                  Top             =   3030
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   15
                  Left            =   2430
                  TabIndex        =   326
                  TabStop         =   0   'False
                  Top             =   2640
                  Width           =   2865
                  _ExtentX        =   5054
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   15
                  Left            =   2040
                  TabIndex        =   169
                  Top             =   2640
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   0
                  Left            =   1350
                  TabIndex        =   164
                  Top             =   1860
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.ComboBox cboMonth 
                  Height          =   315
                  Index           =   1
                  Left            =   1350
                  Style           =   2  'Dropdown List
                  TabIndex        =   161
                  Top             =   1080
                  Width           =   1545
               End
               Begin EMS.SmartTextBox txtYear201 
                  Height          =   315
                  Left            =   1940
                  TabIndex        =   157
                  Top             =   300
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.ComboBox cboMonth 
                  Height          =   315
                  Index           =   0
                  Left            =   1350
                  Style           =   2  'Dropdown List
                  TabIndex        =   159
                  Top             =   690
                  Width           =   1545
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   1
                  Left            =   2040
                  TabIndex        =   167
                  Top             =   2247
                  Width           =   375
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   0
                  Left            =   2040
                  TabIndex        =   165
                  Top             =   1857
                  Width           =   375
               End
               Begin VB.ComboBox cboType 
                  Height          =   315
                  Index           =   0
                  Left            =   1350
                  Style           =   2  'Dropdown List
                  TabIndex        =   163
                  Top             =   1470
                  Width           =   2505
               End
               Begin EMS.SmartTextBox txtYearFrom201 
                  Height          =   315
                  Left            =   3240
                  TabIndex        =   160
                  Top             =   690
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin EMS.SmartTextBox txtYearTo201 
                  Height          =   315
                  Left            =   3240
                  TabIndex        =   162
                  Top             =   1080
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   1
                  Left            =   1350
                  TabIndex        =   166
                  Top             =   2250
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   0
                  Left            =   2430
                  TabIndex        =   172
                  TabStop         =   0   'False
                  Top             =   1860
                  Width           =   2865
                  _ExtentX        =   5054
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   1
                  Left            =   2430
                  TabIndex        =   173
                  TabStop         =   0   'False
                  Top             =   2250
                  Width           =   2865
                  _ExtentX        =   5054
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
                  Index           =   15
                  Left            =   1350
                  TabIndex        =   168
                  Top             =   2640
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   16
                  Left            =   1350
                  TabIndex        =   170
                  Top             =   3030
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtRecBgYear 
                  Height          =   315
                  Index           =   0
                  Left            =   4860
                  TabIndex        =   158
                  Top             =   300
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.Label lblRecBgYear 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Index           =   0
                  Left            =   2620
                  TabIndex        =   382
                  Top             =   360
                  Width           =   2205
               End
               Begin VB.Label Label66 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   915
                  TabIndex        =   327
                  Top             =   3090
                  Width           =   405
               End
               Begin VB.Label Label65 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้ให้เช่า"
                  Height          =   195
                  Left            =   585
                  TabIndex        =   325
                  Top             =   2700
                  Width           =   735
               End
               Begin VB.Label Label44 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1140
                  TabIndex        =   227
                  Top             =   1140
                  Width           =   180
               End
               Begin VB.Label Label43 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3060
                  TabIndex        =   226
                  Top             =   1140
                  Width           =   105
               End
               Begin VB.Label lblYear 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าประจำปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   0
                  Left            =   160
                  TabIndex        =   225
                  Top             =   360
                  Width           =   1740
               End
               Begin VB.Label Label4 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3060
                  TabIndex        =   189
                  Top             =   750
                  Width           =   105
               End
               Begin VB.Label Label3 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าประจำเดือน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   188
                  Top             =   750
                  Width           =   1260
               End
               Begin VB.Label Label2 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   1140
                  TabIndex        =   187
                  Top             =   2310
                  Width           =   180
               End
               Begin VB.Label Label5 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   960
                  TabIndex        =   186
                  Top             =   1920
                  Width           =   360
               End
               Begin VB.Label Label1 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   405
                  TabIndex        =   185
                  Top             =   1530
                  Width           =   915
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "R206"
               Height          =   1200
               Index           =   4
               Left            =   120
               TabIndex        =   232
               Top             =   1600
               Width           =   1335
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   3
                  Left            =   3480
                  TabIndex        =   95
                  Top             =   3360
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin EMS.SmartTextBox txtRentYear 
                  Height          =   315
                  Index           =   2
                  Left            =   3480
                  TabIndex        =   93
                  Top             =   3000
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   5
                  Left            =   1380
                  Style           =   2  'Dropdown List
                  TabIndex        =   92
                  Top             =   3000
                  Width           =   1635
               End
               Begin VB.ComboBox cboMonth 
                  BackColor       =   &H00FFFFFF&
                  Height          =   315
                  Index           =   6
                  Left            =   1380
                  Style           =   2  'Dropdown List
                  TabIndex        =   94
                  Top             =   3360
                  Width           =   1635
               End
               Begin VB.ComboBox cboOrgTask 
                  Height          =   315
                  Index           =   1
                  Left            =   1380
                  Style           =   2  'Dropdown List
                  TabIndex        =   91
                  Top             =   2640
                  Width           =   1620
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   20
                  Left            =   2460
                  TabIndex        =   90
                  TabStop         =   0   'False
                  Top             =   2280
                  Width           =   2800
                  _ExtentX        =   4948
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   19
                  Left            =   2460
                  TabIndex        =   87
                  TabStop         =   0   'False
                  Top             =   1905
                  Width           =   2800
                  _ExtentX        =   4948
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   20
                  Left            =   2070
                  TabIndex        =   86
                  Top             =   1920
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   19
                  Left            =   2070
                  TabIndex        =   89
                  Top             =   2280
                  Width           =   375
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   6
                  Left            =   2070
                  TabIndex        =   83
                  Top             =   1530
                  Width           =   375
               End
               Begin VB.CommandButton cmdRent 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   5
                  Left            =   2070
                  TabIndex        =   80
                  Top             =   1150
                  Width           =   375
               End
               Begin VB.ComboBox cboType 
                  Height          =   315
                  Index           =   2
                  Left            =   1380
                  Style           =   2  'Dropdown List
                  TabIndex        =   78
                  Top             =   760
                  Width           =   2325
               End
               Begin EMS.SmartTextBox txtYear206 
                  Height          =   315
                  Left            =   1380
                  TabIndex        =   77
                  Top             =   390
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   5
                  Left            =   1380
                  TabIndex        =   79
                  Top             =   1150
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   6
                  Left            =   1380
                  TabIndex        =   82
                  Top             =   1530
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   5
                  Left            =   2460
                  TabIndex        =   81
                  TabStop         =   0   'False
                  Top             =   1155
                  Width           =   2800
                  _ExtentX        =   4948
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   6
                  Left            =   2460
                  TabIndex        =   84
                  TabStop         =   0   'False
                  Top             =   1530
                  Width           =   2800
                  _ExtentX        =   4948
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
                  Index           =   19
                  Left            =   1380
                  TabIndex        =   85
                  Top             =   1900
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   20
                  Left            =   1380
                  TabIndex        =   88
                  Top             =   2280
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label77 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าเช่าประจำเดือน"
                  Height          =   195
                  Left            =   60
                  TabIndex        =   342
                  Top             =   3060
                  Width           =   1275
               End
               Begin VB.Label Label76 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Left            =   3150
                  TabIndex        =   341
                  Top             =   3060
                  Width           =   285
               End
               Begin VB.Label Label75 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   840
                  TabIndex        =   340
                  Top             =   3420
                  Width           =   495
               End
               Begin VB.Label Label74 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปี"
                  Height          =   195
                  Left            =   3030
                  TabIndex        =   339
                  Top             =   3420
                  Width           =   405
               End
               Begin VB.Label Label73 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทงาน"
                  Height          =   195
                  Index           =   1
                  Left            =   330
                  TabIndex        =   338
                  Top             =   2700
                  Width           =   1005
               End
               Begin VB.Label Label67 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
                  Height          =   195
                  Index           =   1
                  Left            =   150
                  TabIndex        =   337
                  Top             =   1960
                  Width           =   1185
               End
               Begin VB.Label Label68 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Index           =   1
                  Left            =   390
                  TabIndex        =   336
                  Top             =   2340
                  Width           =   945
               End
               Begin VB.Label Label40 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1155
                  TabIndex        =   236
                  Top             =   1590
                  Width           =   180
               End
               Begin VB.Label Label39 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   975
                  TabIndex        =   233
                  Top             =   1210
                  Width           =   360
               End
               Begin VB.Label Label38 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   420
                  TabIndex        =   235
                  Top             =   820
                  Width           =   915
               End
               Begin VB.Label Label34 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   375
                  TabIndex        =   234
                  Top             =   450
                  Width           =   960
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFFFC0&
               Caption         =   "R210"
               Height          =   1200
               Index           =   7
               Left            =   4320
               TabIndex        =   241
               Top             =   1600
               Width           =   1335
               Begin VB.ComboBox cboDebtor 
                  Height          =   315
                  Left            =   1500
                  Style           =   2  'Dropdown List
                  TabIndex        =   24
                  Top             =   1890
                  Width           =   3705
               End
               Begin VB.OptionButton optPaySeq 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ลูกหนี้สัญญาผ่อนชำระ"
                  Height          =   375
                  Left            =   1470
                  TabIndex        =   22
                  Top             =   1500
                  Width           =   1815
               End
               Begin VB.OptionButton optPayAll 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ลูกหนี้ชำระครั้งเดียว"
                  Height          =   375
                  Left            =   3270
                  TabIndex        =   23
                  Top             =   1500
                  Width           =   1725
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   7
                  Left            =   2580
                  TabIndex        =   18
                  TabStop         =   0   'False
                  Top             =   750
                  Width           =   2610
                  _ExtentX        =   4604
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   8
                  Left            =   2190
                  TabIndex        =   20
                  Top             =   1140
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   7
                  Left            =   2190
                  TabIndex        =   17
                  Top             =   750
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear210 
                  Height          =   315
                  Left            =   1590
                  TabIndex        =   14
                  Top             =   360
                  Width           =   615
                  _ExtentX        =   1085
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   7
                  Left            =   1500
                  TabIndex        =   16
                  Top             =   750
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   8
                  Left            =   1500
                  TabIndex        =   19
                  Top             =   1140
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   8
                  Left            =   2580
                  TabIndex        =   21
                  TabStop         =   0   'False
                  Top             =   1140
                  Width           =   2610
                  _ExtentX        =   4604
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtPaySeqNoFrom 
                  Height          =   315
                  Left            =   1500
                  TabIndex        =   25
                  Top             =   2310
                  Width           =   525
                  _ExtentX        =   926
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   1
                  MaxLength       =   3
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox txtPaySeqNoTo 
                  Height          =   315
                  Left            =   2640
                  TabIndex        =   26
                  Top             =   2310
                  Width           =   525
                  _ExtentX        =   926
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
                  InputStyle      =   1
                  MaxLength       =   3
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox txtRecBgYear 
                  Height          =   315
                  Index           =   4
                  Left            =   4575
                  TabIndex        =   15
                  Top             =   360
                  Width           =   615
                  _ExtentX        =   1085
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
               Begin VB.Label lblRecBgYear 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Index           =   3
                  Left            =   2290
                  TabIndex        =   388
                  Top             =   420
                  Width           =   2205
               End
               Begin VB.Label Label49 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทลูกหนี้"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   390
                  TabIndex        =   248
                  Top             =   1590
                  Width           =   975
               End
               Begin VB.Label Label29 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   2400
                  TabIndex        =   247
                  Top             =   2370
                  Width           =   180
               End
               Begin VB.Label Label28 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "งวดที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   990
                  TabIndex        =   246
                  Top             =   2370
                  Width           =   375
               End
               Begin VB.Label Label27 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชื่อลูกหนี้"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   750
                  TabIndex        =   245
                  Top             =   1920
                  Width           =   615
               End
               Begin VB.Label Label26 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   495
                  TabIndex        =   244
                  Top             =   1140
                  Width           =   915
               End
               Begin VB.Label Label25 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ลูกหนี้ของหน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   45
                  TabIndex        =   243
                  Top             =   810
                  Width           =   1365
               End
               Begin VB.Label Label24 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณที่รับเงิน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   100
                  TabIndex        =   242
                  Top             =   420
                  Width           =   1440
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0FFC0&
               Caption         =   "R209"
               Height          =   1200
               Index           =   6
               Left            =   3045
               TabIndex        =   210
               Top             =   1600
               Width           =   1215
               Begin VB.ComboBox cboFormat 
                  Height          =   315
                  Left            =   3690
                  Style           =   2  'Dropdown List
                  TabIndex        =   51
                  Top             =   270
                  Width           =   1425
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   3
                  Left            =   2130
                  TabIndex        =   56
                  TabStop         =   0   'False
                  Top             =   990
                  Width           =   2985
                  _ExtentX        =   5265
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
               Begin EMS.SmartTextBox txtYear209 
                  Height          =   315
                  Left            =   1880
                  TabIndex        =   50
                  Top             =   270
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Left            =   1050
                  Style           =   2  'Dropdown List
                  TabIndex        =   52
                  Top             =   630
                  Width           =   945
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   4
                  Left            =   1740
                  TabIndex        =   58
                  Top             =   1350
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   3
                  Left            =   1740
                  TabIndex        =   55
                  Top             =   990
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   3
                  Left            =   1050
                  TabIndex        =   54
                  Top             =   990
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   4
                  Left            =   1050
                  TabIndex        =   57
                  Top             =   1350
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   4
                  Left            =   2130
                  TabIndex        =   59
                  TabStop         =   0   'False
                  Top             =   1350
                  Width           =   2985
                  _ExtentX        =   5265
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtRecBgYear 
                  Height          =   315
                  Index           =   3
                  Left            =   4530
                  TabIndex        =   53
                  Top             =   630
                  Width           =   585
                  _ExtentX        =   1032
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
               Begin VB.Label lblRecBgYear 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Index           =   2
                  Left            =   2220
                  TabIndex        =   387
                  Top             =   690
                  Width           =   2205
               End
               Begin VB.Label lblFormat 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รูปแบบรายงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   2550
                  TabIndex        =   371
                  Top             =   330
                  Width           =   1065
               End
               Begin VB.Label Label21 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "งวดที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   615
                  TabIndex        =   214
                  Top             =   690
                  Width           =   375
               End
               Begin VB.Label Label23 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   213
                  Top             =   1020
                  Width           =   690
               End
               Begin VB.Label Label22 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ดอกเบี้ยของปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   212
                  Top             =   330
                  Width           =   1710
               End
               Begin VB.Label Label20 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   211
                  Top             =   1380
                  Width           =   915
               End
            End
         End
         Begin VB.Frame franame 
            BackColor       =   &H00FFFFFF&
            Height          =   705
            Left            =   240
            TabIndex        =   223
            Top             =   -30
            Width           =   5745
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
               TabIndex        =   224
               Top             =   120
               Width           =   5655
            End
         End
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6645
      Top             =   6555
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS247"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS247"
Private Const SCREEN_ID = "ACCS247"
Private Const TITLE_NAME = "รายงาน"

Private mLock As ClsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mCArray_cbo As CgrdArray
Private mCreditor() As CreditorType

Private mCurrentReport As String
Private sCondition As String

Private rpt As clsReport
Private mErrCode As Long

Dim flagPrint As Boolean
Dim FlagSelectRpt As Boolean
Private mRevenueTypeId() As String

Private Enum COL
   C_PUR_INV_NO
   C_PUR_INV_DATE
   C_DOC_NO
   C_DOC_DATE
   C_RENT_ORG_NAME
   C_RENTER_NAME
   C_REF_INV_NO
   C_REF_DOC_NO
   C_REF_DOC_DATE
   C_INV_AMT
   C_SEND_AMT
   C_REMAIN_AMT
   C_REPLY_DOC_NO
   C_REPLY_DOC_DATE
   C_REPLY_REASON
   C_W_REMAIN_AMT
   C_C_REMAIN_AMT
   C_V_REMAIN_AMT
   C_O_REMAIN_AMT
   C_S_REMAIN_AMT
   C_VAT_REMAIN_AMT
   C_COUNT
End Enum

Private Enum COL_215
   C_ORG_CODE
   C_ORG_NAME
   C_INV_W_AMT
   C_RV_W_AMT
   C_REMAIN_W_AMT
   C_INV_C_AMT
   C_RV_C_AMT
   C_REMAIN_C_AMT
   C_INV_V_AMT
   C_RV_V_AMT
   C_REMAIN_V_AMT
   C_INV_O_AMT
   C_RV_O_AMT
   C_REMAIN_O_AMT
   C_INV_S_AMT
   C_RV_S_AMT
   C_REMAIN_S_AMT
'   C_INV_VAT_AMT
'   C_RV_VAT_AMT
'   C_REMAIN_VAT_AMT
   C_TOT_INV_AMT
   C_TOT_RV_AMT
   C_TOT_REMAIN_AMT
   C_ORG_PARENT_CODE
   C_ORG_TASK_NAME
   C_COUNT
End Enum

Private Enum COL_216
   C_ORG_CODE
   C_ORG_NAME
   C_INV_AMT_10
   C_RV_AMT_10
   C_DIF_AMT_10
   C_INV_AMT_11
   C_RV_AMT_11
   C_DIF_AMT_11
   C_INV_AMT_12
   C_RV_AMT_12
   C_DIF_AMT_12
   C_INV_AMT_01
   C_RV_AMT_01
   C_DIF_AMT_01
   C_INV_AMT_02
   C_RV_AMT_02
   C_DIF_AMT_02
   C_INV_AMT_03
   C_RV_AMT_03
   C_DIF_AMT_03
   C_INV_AMT_04
   C_RV_AMT_04
   C_DIF_AMT_04
   C_INV_AMT_05
   C_RV_AMT_05
   C_DIF_AMT_05
   C_INV_AMT_06
   C_RV_AMT_06
   C_DIF_AMT_06
   C_INV_AMT_07
   C_RV_AMT_07
   C_DIF_AMT_07
   C_INV_AMT_08
   C_RV_AMT_08
   C_DIF_AMT_08
   C_INV_AMT_09
   C_RV_AMT_09
   C_DIF_AMT_09
   C_TOT_INV_AMT
   C_TOT_RV_AMT
   C_TOT_DIF_AMT
   C_ORG_PARENT_CODE
   C_ORG_TASK_NAME
   C_COUNT
End Enum

'########################### REVENUE_TYPE ###########################
Private Const REVENUE_TYPE_A20 = 1
Private Const REVENUE_TYPE_A21 = 2
Private Const REVENUE_TYPE_A22 = 3
Private Const REVENUE_TYPE_A23 = 4
Private Const REVENUE_TYPE_A24 = 5
Private Const REVENUE_TYPE_A25 = 6
Private Const REVENUE_TYPE_A26 = 7
Private Const REVENUE_TYPE_A27 = 8
Private Const REVENUE_TYPE_A28 = 9
Private Const REVENUE_TYPE_A29 = 10
Private Const REVENUE_TYPE_A30 = 11
Private Const REVENUE_TYPE_A33 = 14
Private Const REVENUE_TYPE_A34 = 15
Private Const REVENUE_TYPE_A35 = 16
Private Const REVENUE_TYPE_A36 = 17
Private Const REVENUE_TYPE_A37 = 18
Private Const REVENUE_TYPE_A38 = 19
Private Const REVENUE_TYPE_A39 = 20
Private Const REVENUE_TYPE_A41 = 22
Private Const REVENUE_TYPE_A42 = 23
Private Const REVENUE_TYPE_A43 = 24

Private Const REVENUE_TYPE_DESC_A20 = "ค่าเช่าเครื่องจักรกล (งานบำรุง)"
Private Const REVENUE_TYPE_DESC_A21 = "ค่าเช่าเครื่องจักรกล (งานก่อสร้าง)"
Private Const REVENUE_TYPE_DESC_A22 = "ค่าขายทอดตลาด เครื่องจักรกล"
Private Const REVENUE_TYPE_DESC_A23 = "ค่าขายทอดตลาด พัสดุชำรุด"
Private Const REVENUE_TYPE_DESC_A24 = "ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)"
Private Const REVENUE_TYPE_DESC_A25 = "ค่าปรับผิดสัญญา"
Private Const REVENUE_TYPE_DESC_A26 = "รายได้เบ็ดเตล็ดอื่นๆ"
Private Const REVENUE_TYPE_DESC_A27 = "เงินหลักประกันสู้ราคาขายทอดตลาด เครื่องจักรกล"
Private Const REVENUE_TYPE_DESC_A28 = "เงินหลักประกันสู้ราคาขายทอดตลาด พัสดุชำรุด"
Private Const REVENUE_TYPE_DESC_A29 = "เงินประกันสัญญาอื่นๆ"
Private Const REVENUE_TYPE_DESC_A30 = "เงินประกันตัวลูกจ้าง"
Private Const REVENUE_TYPE_DESC_A33 = "ดอกเบี้ยเงินฝากธนาคาร"
Private Const REVENUE_TYPE_DESC_A34 = "เงินประกันสัญญา / เงินหลักประกันสู้ราคาขายทอดตลาดที่ยึดได้"
Private Const REVENUE_TYPE_DESC_A35 = "เงินประกันตัวลูกจ้างที่ยึดได้"
Private Const REVENUE_TYPE_DESC_A36 = "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำนักงาน"
Private Const REVENUE_TYPE_DESC_A37 = "เงินหลักประกันสู้ราคาขายทอดตลาด อาคาร  / สำนักงาน"
Private Const REVENUE_TYPE_DESC_A38 = "ค่าขายทอดตลาด ครุภัณฑ์สำนักงาน"
Private Const REVENUE_TYPE_DESC_A39 = "ค่าขายทอดตลาด อาคาร / สำนักงาน"
Private Const REVENUE_TYPE_DESC_A41 = "รายได้ค่าเช่ารับล่วงหน้า"
Private Const REVENUE_TYPE_DESC_A42 = "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ"
Private Const REVENUE_TYPE_DESC_A43 = "ค่าขายทอดตลาด ครุภัณฑ์สำรวจ"
'#################################################################

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

'==================== TreeView ====================

Private Sub LoadReport()
On Error GoTo ErrHandle
    Dim i As Long
    Dim X As Integer
    
    i = 0
    treeReport.Nodes.Clear
    treeReport.Nodes.Add , tvwFirst, "ACCS247", TITLE_NAME
   
    For X = 0 To FrameCondition.count - 1
        FrameCondition(X).Top = 360
        FrameCondition(X).Left = 90
        FrameCondition(X).Width = 5565
        FrameCondition(X).Visible = False
        FrameCondition(X).BackColor = &HC0FFFF
        FrameCondition(X).Caption = ""
    Next X
  
   FrameCondition(0).Height = 3570
   FrameCondition(1).Height = 4740
   FrameCondition(2).Height = 2100
   FrameCondition(3).Height = 4650
   FrameCondition(4).Height = 3930
   FrameCondition(5).Height = 3135
   FrameCondition(6).Height = 1900
   FrameCondition(7).Height = 2900
   FrameCondition(8).Height = 2300
   FrameCondition(9).Height = 2400
   FrameCondition(10).Height = 3000
   FrameCondition(11).Height = 3255
   FrameCondition(12).Height = 4605
   FrameCondition(13).Height = 3135
   FrameCondition(14).Height = 2430
   
   With treeReport
   
          '1****
         .Nodes.Add "ACCS247", tvwChild, "ACCR201", (i + 1) & ". รายงานสรุปใบแจ้งหนี้ค่าเช่า"
         i = i + 1
         
         '2****
         .Nodes.Add "ACCS247", tvwChild, "ACCR202", (i + 1) & ". รายงานรายละเอียดใบแจ้งหนี้ค่าเช่า"
         i = i + 1
         
         '3****
         .Nodes.Add "ACCS247", tvwChild, "ACCR203", (i + 1) & ". รายงานสรุปใบเสร็จรับเงิน"
         i = i + 1

         '4****
         .Nodes.Add "ACCS247", tvwChild, "ACCR204", (i + 1) & ". รายงานจำนวนวันเฉลี่ยการเรียกเก็บเงิน"
         i = i + 1

         '5****
         .Nodes.Add "ACCS247", tvwChild, "ACCR205", (i + 1) & ". รายงานสรุปรายละเอียดเปรียบเทียบการแจ้งหนี้ค่าเช่า และการรับชำระเงิน"
         i = i + 1

         '6****
         .Nodes.Add "ACCS247", tvwChild, "ACCR206", (i + 1) & ". รายงานรายละเอียดลูกหนี้ค่าเช่า"
         i = i + 1

         '7****
         .Nodes.Add "ACCS247", tvwChild, "ACCR207", (i + 1) & ". รายงานสรุปทะเบียนรายได้ขายทอดตลาด เครื่องจักร"
         i = i + 1

         '8****
         .Nodes.Add "ACCS247", tvwChild, "ACCR208", (i + 1) & ". รายงานสรุปทะเบียนรายได้ขายทอดตลาด พัสดุชำรุด"
         i = i + 1

         '9****
         .Nodes.Add "ACCS247", tvwChild, "ACCR209", (i + 1) & ". รายงานทะเบียนสรุปรายได้ดอกเบี้ยธนาคาร"
         i = i + 1
        
         '10***
         .Nodes.Add "ACCS247", tvwChild, "ACCR210", (i + 1) & ". รายงานทะเบียนสรุปรายได้อุบัติเหตุ (ชดใช้ค่าเสียหาย)"
         i = i + 1

         '11***
         .Nodes.Add "ACCS247", tvwChild, "ACCR211", (i + 1) & ". รายงานทะเบียนสรุปรายได้ค่าปรับผิดสัญญา"
         i = i + 1

         '12***
         .Nodes.Add "ACCS247", tvwChild, "ACCR212", (i + 1) & ". รายงานแบบ EF22 (บัญชีย่อยลูกหนี้ค่าเช่า)"
         i = i + 1
                 
         '13***
         .Nodes.Add "ACCS247", tvwChild, "ACCR213", (i + 1) & ". รายงานใบแจ้งเตือนการค้างชำระค่าเช่าเครื่องจักรกล"
         i = i + 1
         
         '14***
         .Nodes.Add "ACCS247", tvwChild, "ACCR214", (i + 1) & ". รายงานรายชื่อผู้ชำระเงินหลักประกันสู้ราคาขายทอดตลาด"
         i = i + 1
         
         '15***
         .Nodes.Add "ACCS247", tvwChild, "ACCR215", (i + 1) & ". รายงานค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ แยกตามรหัสงาน"
         i = i + 1
         
          '16***
         .Nodes.Add "ACCS247", tvwChild, "ACCR216", (i + 1) & ". รายงานสรุปรายได้ค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ"
         i = i + 1
         
         '17***
         .Nodes.Add "ACCS247", tvwChild, "ACCR217", (i + 1) & ". รายงานสรุปรายได้อื่น ๆ"
         i = i + 1
         
          '18***
         .Nodes.Add "ACCS247", tvwChild, "ACCR218", (i + 1) & ". รายงานสรุปรายได้ขายทอดตลาด ครุภัณฑ์สำนักงาน"
         i = i + 1
         
          '19***
         .Nodes.Add "ACCS247", tvwChild, "ACCR219", (i + 1) & ". รายงานทะเบียนคุมเจ้าหนี้เงินประกันสัญญา / เงินหลักประกันสู้ราคาขายทอดตลาด"
         i = i + 1
         
          '20***
         .Nodes.Add "ACCS247", tvwChild, "ACCR220", (i + 1) & ". รายงานการขอถอนคืนเงินรายได้"
         i = i + 1
         
         '21***
         .Nodes.Add "ACCS247", tvwChild, "ACCR221", (i + 1) & ". รายงานสรุปรายได้ขายทอดตลาด ครุภัณฑ์สำรวจ"
         i = i + 1
         
'         '22***
'         .Nodes.Add "ACCS247", tvwChild, "ACCR222", (i + 1) & ". รายงานสรุปลูกหนี้คงค้างและเจ้าหนี้คงค้าง"
'         i = i + 1
         
   End With
'   Call SetTreePermission(mSCREEN_NO, treeReport, gCurrBudgetEquipType)
   treeReport.Nodes(1).Expanded = True 'แสดงทั้งหมด ของ Tree
   cmdExp215_216.Visible = False
   cmdExp215_216.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub cboMonth_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case cboMonth(Index).Text
      Case JANUARY, FEBRUARY, MARCH, APRIL, MAY, JUNE, JULY, AUGUST, SEPTEMBER
         Select Case Index
            Case 0, 1 'R201
               If Len(txtYear201.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 0 Then txtYearFrom201.Text = txtYear201.Text
               If Index = 1 Then txtYearTo201.Text = txtYear201.Text
               
            Case 2 'R203
               If Len(txtYear203(0).Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               txtYear203(1).Text = txtYear203(0).Text
               
            Case 3, 4 'R204, R205
               If Len(txtYear205.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 3 Then txtRentYear(0).Text = txtYear205.Text
               If Index = 4 Then txtRentYear(1).Text = txtYear205.Text
               
            Case 5, 6 'R206
               If Len(txtYear206.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 5 Then txtRentYear(2).Text = txtYear206.Text
               If Index = 6 Then txtRentYear(3).Text = txtYear206.Text
               
            Case 7, 8 'R215, R216
               If Len(txtYear215.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 7 Then txtRentYear(4).Text = txtYear215.Text
               If Index = 8 Then txtRentYear(5).Text = txtYear215.Text
               
            Case 9, 10 'R202
               If Len(txtYear202.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 9 Then txtRentYear(6).Text = txtYear202.Text
               If Index = 10 Then txtRentYear(7).Text = txtYear202.Text
         End Select
         
      Case OCTOBER, NOVEMBER, DECEMBER
         Select Case Index
            Case 0, 1 'R201
               If Len(txtYear201.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 0 Then txtYearFrom201.Text = val(txtYear201.Text) - 1
               If Index = 1 Then txtYearTo201.Text = val(txtYear201.Text) - 1
               
            Case 2 'R203
               If Len(txtYear203(0).Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               txtYear203(1).Text = val(txtYear203(0).Text) - 1
               
            Case 3, 4 'R204, R205
               If Len(txtYear205.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 3 Then txtRentYear(0).Text = CInt(txtYear205.Text) - 1
               If Index = 4 Then txtRentYear(1).Text = CInt(txtYear205.Text) - 1
               
            Case 5, 6 'R206
               If Len(txtYear206.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 5 Then txtRentYear(2).Text = CInt(txtYear206.Text) - 1
               If Index = 6 Then txtRentYear(3).Text = CInt(txtYear206.Text) - 1
               
            Case 7, 8 'R215, R216
               If Len(txtYear215.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 7 Then txtRentYear(4).Text = CInt(txtYear215.Text) - 1
               If Index = 8 Then txtRentYear(5).Text = CInt(txtYear215.Text) - 1
               
            Case 9, 10 'R202
               If Len(txtYear202.Text) <> 4 Then
                  GoTo BEFORE_EXIT
               End If
               If Index = 9 Then txtRentYear(6).Text = CInt(txtYear202.Text) - 1
               If Index = 10 Then txtRentYear(7).Text = CInt(txtYear202.Text) - 1
               
         End Select
      Case Else
         Select Case Index
            Case 0 'R201
               txtYearFrom201.Text = ""
            Case 1 'R201
               txtYearTo201.Text = ""
            Case 2 'R203
               txtYear203(1).Text = ""
            Case 3
               txtRentYear(0).Text = ""
            Case 4
               txtRentYear(1).Text = ""
            Case 5
               txtRentYear(2).Text = ""
            Case 6
               txtRentYear(3).Text = ""
            Case 7
               txtRentYear(4).Text = ""
            Case 8
               txtRentYear(5).Text = ""
            Case 9
               txtRentYear(6).Text = ""
            Case 10
               txtRentYear(7).Text = ""
         End Select
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRentMMType_Click()
On Error GoTo ErrHandle
   If cboRentMMType.Text = "" Then
        labMonth215(0).Visible = True
        labYear215(0).Visible = True
        labMonth215(1).Visible = True
        labYear215(1).Visible = True
        cboMonth(7).Visible = True
        cboMonth(8).Visible = True
        cboMonth(7).Enabled = False
        cboMonth(8).Enabled = False
        txtRentYear(4).Visible = True
        txtRentYear(5).Visible = True
        txtRentYear(4).Locked = True
        txtRentYear(5).Locked = True
        lblDocDateFr.Visible = False
        mskDate(16).Visible = False
        cmdDate(16).Visible = False
        lblDocDateTo.Visible = False
        mskDate(17).Visible = False
        cmdDate(17).Visible = False
      
   Else
      If cboRentMMType.Text = "ค่าเช่าประจำเดือนตามวันที่หนังสือ" Then
        labMonth215(0).Visible = False
        labYear215(0).Visible = False
        labMonth215(1).Visible = False
        labYear215(1).Visible = False
        cboMonth(7).Visible = False
        cboMonth(8).Visible = False
        cboMonth(7).Enabled = False
        cboMonth(8).Enabled = False
        lblDocDateFr.Visible = True
        mskDate(16).Visible = True
        cmdDate(16).Visible = True
        lblDocDateTo.Visible = True
        mskDate(17).Visible = True
        cmdDate(17).Visible = True
        lblDocDateFr.ForeColor = &HFF0000
        lblDocDateFr.Top = 3210
        mskDate(16).Top = 3210
        cmdDate(16).Top = 3210
        lblDocDateTo.Top = 3210
        mskDate(17).Top = 3210
        cmdDate(17).Top = 3210
        txtRentYear(4).Visible = False
        txtRentYear(5).Visible = False
      Else
        labMonth215(0).Visible = True
        labYear215(0).Visible = True
        labMonth215(1).Visible = True
        labYear215(1).Visible = True
        cboMonth(7).Visible = True
        cboMonth(8).Visible = True
        cboMonth(7).Enabled = True
        cboMonth(8).Enabled = True
        lblDocDateFr.Visible = True
        mskDate(16).Visible = True
        cmdDate(16).Visible = True
        lblDocDateTo.Visible = True
        mskDate(17).Visible = True
        cmdDate(17).Visible = True
        lblDocDateFr.ForeColor = &H80000012
        lblDocDateFr.Top = 4010
        mskDate(16).Top = 3950
        cmdDate(16).Top = 3950
        lblDocDateTo.Top = 4010
        mskDate(17).Top = 3950
        cmdDate(17).Top = 3950
        txtRentYear(4).Visible = True
        txtRentYear(5).Visible = True
      End If
      
      txtRentYear(4).Locked = False
      txtRentYear(5).Locked = False
      
   End If
   
  If mCurrentReport = "ACCR215" And cboRentMMType.Text <> "" Then
      labMonth215(0).ForeColor = &HFF0000
      labYear215(0).ForeColor = &HFF0000
'      lblDocDateFr.ForeColor = &HFF0000
   Else
      labMonth215(0).ForeColor = &H0&
      labYear215(0).ForeColor = &H0&
'      lblDocDateFr.ForeColor = &H0&
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRentMMType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0 'ACCR201
         txtRenterCode(0).Text = ""
         txtRenterCode(0).tag = ""
         txtRenterName(0).Text = ""
         
         txtRenterCode(1).Text = ""
         txtRenterCode(1).tag = ""
         txtRenterName(1).Text = ""
         
         If cboType(Index).listindex = 4 Then
            txtRenterCode(0).Locked = True
            cmdRent(0).Enabled = False
            txtRenterCode(1).Locked = True
            cmdRent(1).Enabled = False
         Else
            txtRenterCode(0).Locked = False
            cmdRent(0).Enabled = True
            txtRenterCode(1).Locked = False
            cmdRent(1).Enabled = True
         End If
         
      Case 1 'ACCR205
         txtRenterCode(3).Text = ""
         txtRenterCode(3).tag = ""
         txtRenterName(3).Text = ""
         
         txtRenterCode(4).Text = ""
         txtRenterCode(4).tag = ""
         txtRenterName(4).Text = ""
         
         If cboType(Index).listindex = 4 Then
            txtRenterCode(3).Locked = True
            cmdRent(3).Enabled = False
            txtRenterCode(4).Locked = True
            cmdRent(4).Enabled = False
         Else
            txtRenterCode(3).Locked = False
            cmdRent(3).Enabled = True
            txtRenterCode(4).Locked = False
            cmdRent(4).Enabled = True
         End If
         
      Case 2 'ACCR206
         txtRenterCode(5).Text = ""
         txtRenterCode(5).tag = ""
         txtRenterName(5).Text = ""
         
         txtRenterCode(6).Text = ""
         txtRenterCode(6).tag = ""
         txtRenterName(6).Text = ""
         
         If cboType(Index).listindex = 4 Then
            txtRenterCode(5).Locked = True
            cmdRent(5).Enabled = False
            txtRenterCode(6).Locked = True
            cmdRent(6).Enabled = False
         Else
            txtRenterCode(5).Locked = False
            cmdRent(5).Enabled = True
            txtRenterCode(6).Locked = False
            cmdRent(6).Enabled = True
         End If
         
      Case 3 'ACCR212
         txtRenterCode(7).Text = ""
         txtRenterCode(7).tag = ""
         txtRenterName(7).Text = ""
         
         If cboType(Index).listindex = 4 Then
            txtRenterCode(7).Locked = True
            cmdRent(7).Enabled = False
         Else
            txtRenterCode(7).Locked = False
            cmdRent(7).Enabled = True
         End If
   
      Case 4 'ACCR213
         txtRenterCode(8).Text = ""
         txtRenterCode(8).tag = ""
         txtRenterName(8).Text = ""
         
         If cboType(Index).listindex = 4 Then
            txtRenterCode(8).Locked = True
            cmdRent(8).Enabled = False
         Else
            txtRenterCode(8).Locked = False
            cmdRent(8).Enabled = True
         End If
         Case 2 'ACCR206
         txtRenterCode(5).Text = ""
         txtRenterCode(5).tag = ""
         txtRenterName(5).Text = ""
         
         txtRenterCode(6).Text = ""
         txtRenterCode(6).tag = ""
         txtRenterName(6).Text = ""
         
         If cboType(Index).listindex = 4 Then
            txtRenterCode(5).Locked = True
            cmdRent(5).Enabled = False
            txtRenterCode(6).Locked = True
            cmdRent(6).Enabled = False
         Else
            txtRenterCode(5).Locked = False
            cmdRent(5).Enabled = True
            txtRenterCode(6).Locked = False
            cmdRent(6).Enabled = True
         End If
         
   Case 5 'ACCR215, ACCR216
         txtRenterCode(9).Text = ""
         txtRenterCode(9).tag = ""
         txtRenterName(9).Text = ""
         
         txtRenterCode(10).Text = ""
         txtRenterCode(10).tag = ""
         txtRenterName(10).Text = ""
         
         If cboType(Index).listindex = 4 Then
            txtRenterCode(9).Locked = True
            cmdRent(9).Enabled = False
            txtRenterCode(10).Locked = True
            cmdRent(10).Enabled = False
         Else
            txtRenterCode(9).Locked = False
            cmdRent(9).Enabled = True
            txtRenterCode(10).Locked = False
            cmdRent(10).Enabled = True
         End If
   
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType202_Click()
On Error GoTo ErrHandle
   
      txtRenterCode(2).Text = ""
      txtRenterCode(2).tag = ""
      txtRenterName(2).Text = ""
      
      txtRenterCode(11).Text = ""
      txtRenterCode(11).tag = ""
      txtRenterName(11).Text = ""
         
   If cboType202.listindex = 4 Then
            txtRenterCode(2).Locked = True
            cmdRent(2).Enabled = False
            txtRenterCode(11).Locked = True
            cmdRent(11).Enabled = False
   Else
            txtRenterCode(2).Locked = False
            cmdRent(2).Enabled = True
            txtRenterCode(11).Locked = False
            cmdRent(11).Enabled = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType202_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = CHK_TRUE Then
      cmdToFile.Enabled = True
      txtTofile.Locked = False
      txtTofile.Text = gAppPathReport & treeReport.SelectedItem.Key & ".csv" 'treeReport.SelectedItem.Key & ".csv"
   Else
      cmdToFile.Enabled = False
      txtTofile.Locked = True
      txtTofile.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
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

Private Sub cmdDetailToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sFileName As String
   Dim ColumnName(0 To COL.C_COUNT) As String
   Dim frm As frmACCS255
   Set frm = New frmACCS255
   
   Dim mArray As CgrdArray
   

   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   frm.Show vbModal
   If frm.pCancel Then
      GoTo BEFORE_EXIT
   End If
   
   sFileName = frm.pFileName
   
   If Not LstToFileDetail_R213(mArray) Then
      GoTo BEFORE_EXIT
   End If
   ColumnName(COL.C_PUR_INV_NO) = "เลขที่เอกสาร"
   ColumnName(COL.C_PUR_INV_DATE) = "วันที่เอกสาร"
   ColumnName(COL.C_DOC_NO) = "เลขที่หนังสือ"
   ColumnName(COL.C_DOC_DATE) = "วันที่หนังสือ"
   ColumnName(COL.C_RENT_ORG_NAME) = "หน่วยงานผู้ให้เช่า"
   ColumnName(COL.C_RENTER_NAME) = "ผู้เช่า"
   ColumnName(COL.C_REF_INV_NO) = "ใบแจ้งหนี้/เพิ่มหนี้เลขที่"
   ColumnName(COL.C_REF_DOC_NO) = "เลขที่หนังสือ"
   ColumnName(COL.C_REF_DOC_DATE) = "ลงวันที่"
   ColumnName(COL.C_INV_AMT) = "จำนวนเงินที่แจ้งหนี้"
   ColumnName(COL.C_SEND_AMT) = "รับเงินจากกรมบัญชีกลาง"
   ColumnName(COL.C_REMAIN_AMT) = "จำนวนเงินที่ค้างชำระ"
   ColumnName(COL.C_REPLY_DOC_NO) = "เลขที่หนังสือตอบรับ"
   ColumnName(COL.C_REPLY_DOC_DATE) = "วันที่หนังสือตอบรับ"
   ColumnName(COL.C_REPLY_REASON) = "เหตุผลการค้างชำระ"
   ColumnName(COL.C_W_REMAIN_AMT) = "จำนวนเงินที่ค้างชำระ รหัส W"
   ColumnName(COL.C_C_REMAIN_AMT) = "จำนวนเงินที่ค้างชำระ รหัส C"
   ColumnName(COL.C_V_REMAIN_AMT) = "จำนวนเงินที่ค้างชำระ รหัส V"
   ColumnName(COL.C_O_REMAIN_AMT) = "จำนวนเงินที่ค้างชำระ รหัส O"
   ColumnName(COL.C_S_REMAIN_AMT) = "จำนวนเงินที่ค้างชำระ รหัส S"
   ColumnName(COL.C_VAT_REMAIN_AMT) = "VAT ที่ค้างชำระ "

   If Not ExportFile.ExportFile(sFileName, ColumnName, mArray) Then GoTo BEFORE_EXIT
   MsgBox "นำลงไฟล์ข้อมูลแบบละเอียดเรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LstToFileDetail_R213(ByRef mArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   
   Dim rcode As Long
   Dim pSASD As Long
   Dim rowCount As Long
   Dim i As Long
   Dim pData(0 To COL.C_COUNT) As String
   Dim cls As clsPipeData
   Dim sRenterType As String
   
   Dim sTmpNo As String
   Dim dblInvAmt As Double
   Dim dblSendAmt As Double
   Dim dblRemainAmt As Double
   Dim dblWAmt As Double
   Dim dblSAmt As Double
   Dim dblVAmt As Double
   Dim dblOAmt As Double
   Dim dblCAmt As Double
   Dim dblVatAmt As Double

   LstToFileDetail_R213 = False
   
   sRenterType = GetRenterTypeCode(cboType(4).Text)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear213.Text) Then GoTo BEFORE_EXIT
   
   If mskOrg(11).tag <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskOrg(11).tag) Then GoTo BEFORE_EXIT
   End If
   
   If sRenterType <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRenterType) Then GoTo BEFORE_EXIT
   End If
   
   If txtRenterCode(8).tag <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", txtRenterCode(8).tag) Then GoTo BEFORE_EXIT
   End If

   If mskDate(8).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "PURSUE_DATE_FR", DateDMY2YMD(mskDate(8).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PURSUE_DATE_TO", DateDMY2YMD(mskDate(9).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, "A2_RepACCR213", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set mArray = New CgrdArray
   Call mArray.Init(COL.C_COUNT)

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_PUR_INV_NO, "PUR_INV_NO")
   Call cls.SetValue(COL.C_PUR_INV_DATE, "PUR_INV_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_REF_INV_NO, "REF_INV_NO")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_REF_DOC_DATE, "REF_DOC_DATE")
   Call cls.SetValue(COL.C_INV_AMT, "INV_AMT")
   Call cls.SetValue(COL.C_SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.C_REPLY_DOC_NO, "REPLY_DOC_NO")
   Call cls.SetValue(COL.C_REPLY_DOC_DATE, "REPLY_DOC_DATE")
   Call cls.SetValue(COL.C_REPLY_REASON, "REPLY_REASON")
   Call cls.SetValue(COL.C_W_REMAIN_AMT, "W_REMAIN_AMT")
   Call cls.SetValue(COL.C_C_REMAIN_AMT, "C_REMAIN_AMT")
   Call cls.SetValue(COL.C_V_REMAIN_AMT, "V_REMAIN_AMT")
   Call cls.SetValue(COL.C_O_REMAIN_AMT, "O_REMAIN_AMT")
   Call cls.SetValue(COL.C_S_REMAIN_AMT, "S_REMAIN_AMT")
   Call cls.SetValue(COL.C_VAT_REMAIN_AMT, "VAT_REMAIN_AMT")

   dblInvAmt = 0
   dblSendAmt = 0
   dblRemainAmt = 0
   dblWAmt = 0
   dblSAmt = 0
   dblVAmt = 0
   dblOAmt = 0
   dblCAmt = 0
   dblVatAmt = 0
   
   Dim sTmpAddNo As String

   For i = 1 To rowCount

      pData(COL.C_PUR_INV_NO) = cls.GetValue(COL.C_PUR_INV_NO)
      sTmpAddNo = pData(COL.C_PUR_INV_NO)
      
      If i = 1 Then
         sTmpNo = pData(COL.C_PUR_INV_NO)
      End If
      
      If sTmpNo <> pData(COL.C_PUR_INV_NO) Then
         pData(COL.C_PUR_INV_NO) = ""
         pData(COL.C_PUR_INV_DATE) = ""
         pData(COL.C_DOC_NO) = ""
         pData(COL.C_DOC_DATE) = ""
         pData(COL.C_RENT_ORG_NAME) = ""
         pData(COL.C_RENTER_NAME) = ""
         pData(COL.C_REF_INV_NO) = ""
         pData(COL.C_REF_DOC_NO) = ""
         pData(COL.C_REF_DOC_DATE) = "รวม"
         pData(COL.C_INV_AMT) = Format_Money(str(dblInvAmt))
         pData(COL.C_SEND_AMT) = Format_Money(str(dblSendAmt))
         pData(COL.C_REMAIN_AMT) = Format_Money(str(dblRemainAmt))
         pData(COL.C_REPLY_DOC_NO) = ""
         pData(COL.C_REPLY_DOC_DATE) = ""
         pData(COL.C_REPLY_REASON) = ""
         pData(COL.C_W_REMAIN_AMT) = Format_Money(str(dblWAmt))
         pData(COL.C_C_REMAIN_AMT) = Format_Money(str(dblCAmt))
         pData(COL.C_V_REMAIN_AMT) = Format_Money(str(dblVAmt))
         pData(COL.C_O_REMAIN_AMT) = Format_Money(str(dblOAmt))
         pData(COL.C_S_REMAIN_AMT) = Format_Money(str(dblSAmt))
         pData(COL.C_VAT_REMAIN_AMT) = Format_Money(str(dblVatAmt))
         
         dblInvAmt = 0
         dblSendAmt = 0
         dblRemainAmt = 0
         dblWAmt = 0
         dblSAmt = 0
         dblVAmt = 0
         dblOAmt = 0
         dblCAmt = 0
         dblVatAmt = 0
         
         mArray.Add pData
      End If
      
      pData(COL.C_PUR_INV_NO) = sTmpAddNo
      pData(COL.C_PUR_INV_DATE) = ThaiDate(cls.GetValue(COL.C_PUR_INV_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_REF_INV_NO) = cls.GetValue(COL.C_REF_INV_NO)
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pData(COL.C_REF_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_REF_DOC_DATE))
      pData(COL.C_INV_AMT) = Format_Money(cls.GetValue(COL.C_INV_AMT))
      pData(COL.C_SEND_AMT) = Format_Money(cls.GetValue(COL.C_SEND_AMT))
      pData(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_REMAIN_AMT))
      pData(COL.C_REPLY_DOC_NO) = cls.GetValue(COL.C_REPLY_DOC_NO)
      pData(COL.C_REPLY_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_REPLY_DOC_DATE))
      pData(COL.C_REPLY_REASON) = cls.GetValue(COL.C_REPLY_REASON)
      pData(COL.C_W_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_W_REMAIN_AMT))
      pData(COL.C_C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_C_REMAIN_AMT))
      pData(COL.C_V_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_V_REMAIN_AMT))
      pData(COL.C_O_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_O_REMAIN_AMT))
      pData(COL.C_S_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_S_REMAIN_AMT))
      pData(COL.C_VAT_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_VAT_REMAIN_AMT))
      
      dblInvAmt = dblInvAmt + CDbl(Unformat_Money(pData(COL.C_INV_AMT)))
      dblSendAmt = dblSendAmt + CDbl(Unformat_Money(pData(COL.C_SEND_AMT)))
      dblRemainAmt = dblRemainAmt + CDbl(Unformat_Money(pData(COL.C_REMAIN_AMT)))
      dblWAmt = dblWAmt + CDbl(Unformat_Money(pData(COL.C_W_REMAIN_AMT)))
      dblCAmt = dblCAmt + CDbl(Unformat_Money(pData(COL.C_C_REMAIN_AMT)))
      dblVAmt = dblVAmt + CDbl(Unformat_Money(pData(COL.C_V_REMAIN_AMT)))
      dblOAmt = dblOAmt + CDbl(Unformat_Money(pData(COL.C_O_REMAIN_AMT)))
      dblSAmt = dblSAmt + CDbl(Unformat_Money(pData(COL.C_S_REMAIN_AMT)))
      dblVatAmt = dblVatAmt + CDbl(Unformat_Money(pData(COL.C_VAT_REMAIN_AMT)))
      
      If sTmpNo = pData(COL.C_PUR_INV_NO) And i <> 1 Then
         pData(COL.C_PUR_INV_NO) = ""
         pData(COL.C_PUR_INV_DATE) = ""
         pData(COL.C_DOC_NO) = ""
         pData(COL.C_DOC_DATE) = ""
         pData(COL.C_RENT_ORG_NAME) = ""
         pData(COL.C_RENTER_NAME) = ""
         
      End If
      
      mArray.Add pData
      sTmpNo = pData(COL.C_PUR_INV_NO)
   Next i
   
   pData(COL.C_PUR_INV_NO) = ""
   pData(COL.C_PUR_INV_DATE) = ""
   pData(COL.C_DOC_NO) = ""
   pData(COL.C_DOC_DATE) = ""
   pData(COL.C_RENT_ORG_NAME) = ""
   pData(COL.C_RENTER_NAME) = ""
   pData(COL.C_REF_INV_NO) = ""
   pData(COL.C_REF_DOC_NO) = ""
   pData(COL.C_REF_DOC_DATE) = "รวม"
   pData(COL.C_INV_AMT) = Format_Money(str(dblInvAmt))
   pData(COL.C_SEND_AMT) = Format_Money(str(dblSendAmt))
   pData(COL.C_REMAIN_AMT) = Format_Money(str(dblRemainAmt))
   pData(COL.C_REPLY_DOC_NO) = ""
   pData(COL.C_REPLY_DOC_DATE) = ""
   pData(COL.C_REPLY_REASON) = ""
   pData(COL.C_W_REMAIN_AMT) = Format_Money(str(dblWAmt))
   pData(COL.C_C_REMAIN_AMT) = Format_Money(str(dblCAmt))
   pData(COL.C_V_REMAIN_AMT) = Format_Money(str(dblVAmt))
   pData(COL.C_O_REMAIN_AMT) = Format_Money(str(dblOAmt))
   pData(COL.C_S_REMAIN_AMT) = Format_Money(str(dblSAmt))
   pData(COL.C_VAT_REMAIN_AMT) = Format_Money(str(dblVatAmt))

   mArray.Add pData
   
   LstToFileDetail_R213 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstToFileDetailR213")
   err.Raise gErrhandler.LastErrNo, "LstToFileDetailR213", gErrhandler.LastErrMsg
End Function

Private Function ClearArray(ByRef pData() As Double) As Boolean
On Error GoTo ErrHandle
   
   ClearArray = False
   Dim i As Integer
   For i = 1 To 12
      pData(i) = 0
   Next i
   
   ClearArray = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearArray")
   err.Raise gErrhandler.LastErrNo, "ClearArray", gErrhandler.LastErrMsg
End Function

Private Function GetConditionString() As Boolean
On Error GoTo ErrHandle
   
   GetConditionString = False
        
   'Set Condition String
   sCondition = "ปีงบประมาณ: " & txtYear215.Text
   If mskDate(10).Text <> gConstMskDate Then
        If (mskDate(11).Text <> gConstMskDate) And (mskDate(11).Text <> mskDate(10).Text) Then
            sCondition = sCondition & ", วันที่รับเงินจาก: " & mskDate(10).Text & " ถึง " & mskDate(11).Text
        Else
            sCondition = sCondition & ", วันที่รับเงิน: " & mskDate(10).Text
        End If
   End If
   
   If mskOrg(13).Text <> gConstOrgFormat Then
        If (mskOrg(14).Text <> gConstOrgFormat) And (mskOrg(14).Text <> mskOrg(13).Text) Then
            sCondition = sCondition & ", ศูนย์ผู้ให้เช่าต้นสังกัด (Pool): " & mskOrg(13).Text & " ถึง " & mskOrg(14).Text
        Else
            sCondition = sCondition & ", ศูนย์ผู้ให้เช่าต้นสังกัด (Pool): " & txtOrgName(13).Text
        End If
   End If
   
   sCondition = sCondition & ", ประเภทผู้เช่า: " & cboType(5).Text
   
   If txtRenterCode(9).Text <> "" Then
        If (txtRenterCode(10).Text <> "") And (txtRenterCode(10).Text <> txtRenterCode(9).Text) Then
            sCondition = sCondition & ", ผู้เช่า: " & txtRenterCode(9).Text & " ถึง " & txtRenterCode(10).Text
        Else
            sCondition = sCondition & ", ผู้เช่า: " & txtRenterName(9).Text
        End If
   End If
   
   If cboRentMMType.Text <> "" Then
        sCondition = sCondition & ", ประเภทค่าเช่าประจำเดือน: " & cboRentMMType.Text
   End If
   
   If (cboMonth(7).Text <> "") And (cboRentMMType.Text <> "ค่าเช่าประจำเดือนตามวันที่หนังสือ") Then
        If (cboMonth(8).Text <> "") And (cboMonth(8).Text <> cboMonth(7).Text) Then
            sCondition = sCondition & ", เดือน/ ปี: " & cboMonth(7).Text & " " & txtRentYear(4).Text & " ถึง " & cboMonth(8).Text & " " & txtRentYear(5).Text
        Else
            sCondition = sCondition & ", เดือน/ ปี: " & cboMonth(7).Text & " " & txtRentYear(4).Text
        End If
   End If
   
'   If (mskDate(16).Text <> gConstMskDate) And (cboRentMMType.Text = "ค่าเช่าประจำเดือนตามวันที่หนังสือ") Then
   If (mskDate(16).Text <> gConstMskDate) Then
        If (mskDate(16).Text <> gConstMskDate) And (mskDate(17).Text <> mskDate(16).Text) Then
            sCondition = sCondition & ", วันที่หนังสือจาก: " & mskDate(16).Text & " ถึง " & mskDate(17).Text
        Else
            sCondition = sCondition & ", วันที่หนังสือ: " & mskDate(16).Text
        End If
   End If
   
   GetConditionString = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetConditionString")
   err.Raise gErrhandler.LastErrNo, "GetConditionString", gErrhandler.LastErrMsg
End Function

Private Function A2_RepACCR215(ByRef mArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   
   Dim rcode As Long
   Dim pSASD As Long
   Dim rowCount As Long
   Dim i As Long
   Dim pData(0 To COL_215.C_COUNT) As String
   Dim cls As clsPipeData
   
   Dim oldOrgParent As String
   Dim newOrgParent As String
   Dim oldOrgTask As String
   Dim newOrgTask As String
   Dim pRenterType As String
   Dim pMonthFrom As String
   Dim pMonthTo As String
   Dim pRentYyyyMmFr As String
   Dim pRentYyyyMmTo As String
   Dim rentMonthType As String
   
    ' แจ้งหนี้
   Dim invoiceW As Double
   Dim invoiceC As Double
   Dim invoiceV As Double
   Dim invoiceO As Double
   Dim invoiceS As Double
   Dim invoiceVAT As Double
   
   Dim invTaskW As Double
   Dim invTaskC As Double
   Dim invTaskV As Double
   Dim invTaskO As Double
   Dim invTaskS As Double
   Dim invTaskVAT As Double
   
   ' รับเงิน
   Dim receiveW As Double
   Dim receiveC As Double
   Dim receiveV As Double
   Dim receiveO As Double
   Dim receiveS As Double
   Dim receiveVAT As Double
   
   Dim recTaskW As Double
   Dim recTaskC As Double
   Dim recTaskV As Double
   Dim recTaskO As Double
   Dim recTaskS As Double
   Dim recTaskVAT As Double
   
      ' คงเหลือ
   Dim remainW As Double
   Dim remainC As Double
   Dim remainV As Double
   Dim remainO As Double
   Dim remainS As Double
   Dim remainVAT As Double
   
   Dim remainTaskW As Double
   Dim remainTaskC As Double
   Dim remainTaskV As Double
   Dim remainTaskO As Double
   Dim remainTaskS As Double
   Dim remainTaskVAT As Double
   
   ' รวม
   Dim invoiceAmt As Double
   Dim receiveAmt As Double
   Dim remainAmt As Double
   
   Dim invTaskAmt As Double
   Dim recTaskAmt As Double
   Dim remainTaskAmt As Double
   
   ' รวมทั้งสิ้น
   Dim totalRemainW As Double
   Dim totalRemainC As Double
   Dim totalRemainV As Double
   Dim totalRemainO As Double
   Dim totalRemainS As Double
   Dim totalRemainVAT As Double
   Dim totalInvW As Double
   Dim totalInvC As Double
   Dim totalInvV As Double
   Dim totalInvO As Double
   Dim totalInvS As Double
   Dim totalInvVAT As Double
   Dim totalRvW As Double
   Dim totalRvC As Double
   Dim totalRvV As Double
   Dim totalRvO As Double
   Dim totalRvS As Double
   Dim totalRvVAT As Double
   Dim totalInvoice As Double
   Dim totalReceive As Double
   Dim totalRemain As Double
   Dim strCondition As String
   
   A2_RepACCR215 = False
   
   pRenterType = GetRenterTypeCode(cboType(5).Text)
   
   'Set Condition String
   strCondition = "ปีงบประมาณ: " & txtYear215.Text
   If mskDate(10).Text <> gConstMskDate Then
        If (mskDate(11).Text <> gConstMskDate) And (mskDate(11).Text <> mskDate(10).Text) Then
            strCondition = strCondition & ", วันที่รับเงินจาก: " & mskDate(10).Text & " ถึง " & mskDate(11).Text
        Else
            strCondition = strCondition & ", วันที่รับเงิน: " & mskDate(10).Text
        End If
   End If
   
   If mskOrg(13).Text <> gConstOrgFormat Then
        If (mskOrg(14).Text <> gConstOrgFormat) And (mskOrg(14).Text <> mskOrg(13).Text) Then
            strCondition = strCondition & ", ศูนย์ผู้ให้เช่าต้นสังกัด (Pool): " & mskOrg(13).Text & " ถึง " & mskOrg(14).Text
        Else
            strCondition = strCondition & ", ศูนย์ผู้ให้เช่าต้นสังกัด (Pool): " & txtOrgName(13).Text
        End If
   End If
   
   strCondition = strCondition & ", ประเภทผู้เช่า: " & cboType(5).Text
   
   If txtRenterCode(9).Text <> "" Then
        If (txtRenterCode(10).Text <> "") And (txtRenterCode(10).Text <> txtRenterCode(9).Text) Then
            strCondition = strCondition & ", ผู้เช่า: " & txtRenterCode(9).Text & " ถึง " & txtRenterCode(10).Text
        Else
            strCondition = strCondition & ", ผู้เช่า: " & txtRenterName(9).Text
        End If
   End If
   
   strCondition = strCondition & ", ประเภทค่าเช่าประจำเดือน: " & cboRentMMType.Text
   
   If cboMonth(7).Text <> "" Then
        If (cboMonth(8).Text <> "") And (cboMonth(8).Text <> cboMonth(7).Text) Then
            strCondition = strCondition & ", เดือน/ ปี: " & cboMonth(7).Text & " " & txtRentYear(4).Text & " ถึง " & cboMonth(8).Text & " " & txtRentYear(5).Text
        Else
            strCondition = strCondition & ", เดือน/ ปี: " & cboMonth(7).Text & " " & txtRentYear(4).Text
        End If
   End If
   
   If mskDate(16).Text <> gConstMskDate Then
        If (mskDate(17).Text <> gConstMskDate) And (mskDate(17).Text <> mskDate(16).Text) Then
            strCondition = strCondition & ", " & lblDocDateFr.Caption & ": " & mskDate(16).Text & " ถึง " & mskDate(17).Text
        Else
            strCondition = strCondition & ", " & lblDocDateFr.Caption & ": " & mskDate(16).Text
        End If
   End If
   
   'Set Input Service
   If cboMonth(7).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(7), pMonthFrom)
      pMonthFrom = Format$(val(pMonthFrom), "00")
      pRentYyyyMmFr = Trim(txtRentYear(4).Text) & pMonthFrom
   End If

   If cboMonth(8).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(8), pMonthTo)
      pMonthTo = Format$(val(pMonthTo), "00")
      pRentYyyyMmTo = Trim(txtRentYear(5).Text) & pMonthTo
   End If
      
   If cboRentMMType.Text = "ค่าเช่าประจำเดือนตามการใช้งาน" Then
      rentMonthType = "E"
   ElseIf cboRentMMType.Text = "ค่าเช่าประจำเดือนตามวันที่หนังสือ" Then
      rentMonthType = "A"
   Else
      rentMonthType = ""
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear215.Text) Then GoTo BEFORE_EXIT

   If mskOrg(13).Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(mskOrg(13).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If mskOrg(14).Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mskOrg(14).Text)) Then GoTo BEFORE_EXIT
   End If
    
   If mskDate(10).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", DateDMY2YMD(mskDate(10).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", DateDMY2YMD(mskDate(11).Text)) Then GoTo BEFORE_EXIT
   End If

   If mskDate(16).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(16).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(17).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH_TYPE", rentMonthType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_FR", pRentYyyyMmFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_TO", pRentYyyyMmTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", pRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", txtRenterCode(9).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", txtRenterCode(10).Text) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_RepACCR215", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set mArray = New CgrdArray
   Call mArray.Init(COL_215.C_COUNT)
'
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL_215.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL_215.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL_215.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL_215.C_INV_W_AMT, "INV_W_AMT")
   Call cls.SetValue(COL_215.C_RV_W_AMT, "RV_W_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_W_AMT, "REMAIN_W_AMT")
   Call cls.SetValue(COL_215.C_INV_C_AMT, "INV_C_AMT")
   Call cls.SetValue(COL_215.C_RV_C_AMT, "RV_C_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_C_AMT, "REMAIN_C_AMT")
   Call cls.SetValue(COL_215.C_INV_V_AMT, "INV_V_AMT")
   Call cls.SetValue(COL_215.C_RV_V_AMT, "RV_V_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_V_AMT, "REMAIN_V_AMT")
   Call cls.SetValue(COL_215.C_INV_O_AMT, "INV_O_AMT")
   Call cls.SetValue(COL_215.C_RV_O_AMT, "RV_O_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_O_AMT, "REMAIN_O_AMT")
   Call cls.SetValue(COL_215.C_INV_S_AMT, "INV_S_AMT")
   Call cls.SetValue(COL_215.C_RV_S_AMT, "RV_S_AMT")
   Call cls.SetValue(COL_215.C_REMAIN_S_AMT, "REMAIN_S_AMT")
   Call cls.SetValue(COL_215.C_TOT_INV_AMT, "TOT_INV_AMT")
   Call cls.SetValue(COL_215.C_TOT_RV_AMT, "TOT_RV_AMT")
   Call cls.SetValue(COL_215.C_TOT_REMAIN_AMT, "TOT_REMAIN_AMT")
   Call cls.SetValue(COL_215.C_ORG_PARENT_CODE, "ORG_PARENT_CODE")
   Call cls.SetValue(COL_215.C_ORG_TASK_NAME, "ORG_TASK_NAME")
   oldOrgParent = ""
   newOrgParent = ""
   oldOrgTask = ""
   newOrgTask = ""
   invoiceW = 0
   invoiceC = 0
   invoiceV = 0
   invoiceO = 0
   invoiceS = 0
   invoiceVAT = 0
   invTaskW = 0
   invTaskC = 0
   invTaskV = 0
   invTaskO = 0
   invTaskS = 0
   invTaskVAT = 0
   
   receiveW = 0
   receiveC = 0
   receiveV = 0
   receiveO = 0
   receiveS = 0
   receiveVAT = 0
   recTaskW = 0
   recTaskC = 0
   recTaskV = 0
   recTaskO = 0
   recTaskS = 0
   recTaskVAT = 0
   
   remainW = 0
   remainC = 0
   remainV = 0
   remainO = 0
   remainS = 0
   remainVAT = 0
   remainTaskW = 0
   remainTaskC = 0
   remainTaskV = 0
   remainTaskO = 0
   remainTaskS = 0
   remainTaskVAT = 0
   
   invoiceAmt = 0
   receiveAmt = 0
   remainAmt = 0
   invTaskAmt = 0
   recTaskAmt = 0
   remainTaskAmt = 0
   totalRemainW = 0
   totalRemainC = 0
   totalRemainV = 0
   totalRemainO = 0
   totalRemainS = 0
   totalRemainVAT = 0
   totalInvW = 0
   totalInvC = 0
   totalInvV = 0
   totalInvO = 0
   totalInvS = 0
   totalInvVAT = 0
   totalRvW = 0
   totalRvC = 0
   totalRvV = 0
   totalRvO = 0
   totalRvS = 0
   totalRvVAT = 0
   totalInvoice = 0
   totalReceive = 0
   totalRemain = 0

   For i = 1 To rowCount
      newOrgParent = cls.GetValue(COL_215.C_ORG_PARENT_CODE)
      newOrgTask = cls.GetValue(COL_215.C_ORG_TASK_NAME)
      
      If i = 1 Then
        oldOrgParent = newOrgParent
        oldOrgTask = newOrgTask
        
         pData(COL_215.C_ORG_CODE) = "เงื่อนไข "
         pData(COL_215.C_ORG_NAME) = strCondition
         pData(COL_215.C_INV_W_AMT) = ""
         pData(COL_215.C_RV_W_AMT) = ""
         pData(COL_215.C_REMAIN_W_AMT) = ""
         pData(COL_215.C_INV_C_AMT) = ""
         pData(COL_215.C_RV_C_AMT) = ""
         pData(COL_215.C_REMAIN_C_AMT) = ""
         pData(COL_215.C_INV_V_AMT) = ""
         pData(COL_215.C_RV_V_AMT) = ""
         pData(COL_215.C_REMAIN_V_AMT) = ""
         pData(COL_215.C_INV_O_AMT) = ""
         pData(COL_215.C_RV_O_AMT) = ""
         pData(COL_215.C_REMAIN_O_AMT) = ""
         pData(COL_215.C_INV_S_AMT) = ""
         pData(COL_215.C_RV_S_AMT) = ""
         pData(COL_215.C_REMAIN_S_AMT) = ""
         pData(COL_215.C_TOT_INV_AMT) = ""
         pData(COL_215.C_TOT_RV_AMT) = ""
         pData(COL_215.C_TOT_REMAIN_AMT) = ""
         mArray.Add pData
      End If

      'รวมตาม Pool
      If newOrgParent <> oldOrgParent Then
         pData(COL_215.C_ORG_CODE) = ""
         pData(COL_215.C_ORG_NAME) = "รวม"
         pData(COL_215.C_INV_W_AMT) = Format_Money(str(invoiceW))
         pData(COL_215.C_RV_W_AMT) = Format_Money(str(receiveW))
         pData(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainW))
         pData(COL_215.C_INV_C_AMT) = Format_Money(str(invoiceC))
         pData(COL_215.C_RV_C_AMT) = Format_Money(str(receiveC))
         pData(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainC))
         pData(COL_215.C_INV_V_AMT) = Format_Money(str(invoiceV))
         pData(COL_215.C_RV_V_AMT) = Format_Money(str(receiveV))
         pData(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainV))
         pData(COL_215.C_INV_O_AMT) = Format_Money(str(invoiceO))
         pData(COL_215.C_RV_O_AMT) = Format_Money(str(receiveO))
         pData(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainO))
         pData(COL_215.C_INV_S_AMT) = Format_Money(str(invoiceS))
         pData(COL_215.C_RV_S_AMT) = Format_Money(str(receiveS))
         pData(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainS))
         pData(COL_215.C_TOT_INV_AMT) = Format_Money(str(invoiceAmt))
         pData(COL_215.C_TOT_RV_AMT) = Format_Money(str(receiveAmt))
         pData(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainAmt))
         mArray.Add pData
         
         invoiceW = 0
         invoiceC = 0
         invoiceV = 0
         invoiceO = 0
         invoiceS = 0
         invoiceVAT = 0
         receiveW = 0
         receiveC = 0
         receiveV = 0
         receiveO = 0
         receiveS = 0
         receiveVAT = 0
         remainW = 0
         remainC = 0
         remainV = 0
         remainO = 0
         remainS = 0
         remainVAT = 0
         invoiceAmt = 0
         receiveAmt = 0
         remainAmt = 0
      End If
      
      'รวมตาม Task
       If newOrgTask <> oldOrgTask Then
         pData(COL_215.C_ORG_CODE) = ""
         pData(COL_215.C_ORG_NAME) = "รวม" & oldOrgTask
         pData(COL_215.C_INV_W_AMT) = Format_Money(str(invTaskW))
         pData(COL_215.C_RV_W_AMT) = Format_Money(str(recTaskW))
         pData(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainTaskW))
         pData(COL_215.C_INV_C_AMT) = Format_Money(str(invTaskC))
         pData(COL_215.C_RV_C_AMT) = Format_Money(str(recTaskC))
         pData(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainTaskC))
         pData(COL_215.C_INV_V_AMT) = Format_Money(str(invTaskV))
         pData(COL_215.C_RV_V_AMT) = Format_Money(str(recTaskV))
         pData(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainTaskV))
         pData(COL_215.C_INV_O_AMT) = Format_Money(str(invTaskO))
         pData(COL_215.C_RV_O_AMT) = Format_Money(str(recTaskO))
         pData(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainTaskO))
         pData(COL_215.C_INV_S_AMT) = Format_Money(str(invTaskS))
         pData(COL_215.C_RV_S_AMT) = Format_Money(str(recTaskS))
         pData(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainTaskS))
         pData(COL_215.C_TOT_INV_AMT) = Format_Money(str(invTaskAmt))
         pData(COL_215.C_TOT_RV_AMT) = Format_Money(str(recTaskAmt))
         pData(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainTaskAmt))
         
         invTaskW = 0
         invTaskC = 0
         invTaskV = 0
         invTaskO = 0
         invTaskS = 0
         invTaskVAT = 0
         recTaskW = 0
         recTaskC = 0
         recTaskV = 0
         recTaskO = 0
         recTaskS = 0
         recTaskVAT = 0
         remainTaskW = 0
         remainTaskC = 0
         remainTaskV = 0
         remainTaskO = 0
         remainTaskS = 0
         remainTaskVAT = 0
         invTaskAmt = 0
         recTaskAmt = 0
         remainTaskAmt = 0
         mArray.Add pData
      End If
      
         pData(COL_215.C_ORG_CODE) = cls.GetValue(COL_215.C_ORG_CODE)
         pData(COL_215.C_ORG_NAME) = cls.GetValue(COL_215.C_ORG_NAME)
         pData(COL_215.C_INV_W_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_W_AMT))
         pData(COL_215.C_RV_W_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_W_AMT))
         pData(COL_215.C_REMAIN_W_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_W_AMT))
         pData(COL_215.C_INV_C_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_C_AMT))
         pData(COL_215.C_RV_C_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_C_AMT))
         pData(COL_215.C_REMAIN_C_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_C_AMT))
         pData(COL_215.C_INV_V_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_V_AMT))
         pData(COL_215.C_RV_V_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_V_AMT))
         pData(COL_215.C_REMAIN_V_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_V_AMT))
         pData(COL_215.C_INV_O_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_O_AMT))
         pData(COL_215.C_RV_O_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_O_AMT))
         pData(COL_215.C_REMAIN_O_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_O_AMT))
         pData(COL_215.C_INV_S_AMT) = Format_Money(cls.GetValue(COL_215.C_INV_S_AMT))
         pData(COL_215.C_RV_S_AMT) = Format_Money(cls.GetValue(COL_215.C_RV_S_AMT))
         pData(COL_215.C_REMAIN_S_AMT) = Format_Money(cls.GetValue(COL_215.C_REMAIN_S_AMT))
         pData(COL_215.C_TOT_INV_AMT) = Format_Money(cls.GetValue(COL_215.C_TOT_INV_AMT))
         pData(COL_215.C_TOT_RV_AMT) = Format_Money(cls.GetValue(COL_215.C_TOT_RV_AMT))
         pData(COL_215.C_TOT_REMAIN_AMT) = Format_Money(cls.GetValue(COL_215.C_TOT_REMAIN_AMT))
            
         ' เก็บค่าผลรวมตาม Poll
         invoiceW = invoiceW + CDbl(Unformat_Money(pData(COL_215.C_INV_W_AMT)))
         invoiceC = invoiceC + CDbl(Unformat_Money(pData(COL_215.C_INV_C_AMT)))
         invoiceV = invoiceV + CDbl(Unformat_Money(pData(COL_215.C_INV_V_AMT)))
         invoiceO = invoiceO + CDbl(Unformat_Money(pData(COL_215.C_INV_O_AMT)))
         invoiceS = invoiceS + CDbl(Unformat_Money(pData(COL_215.C_INV_S_AMT)))
'         invoiceVAT = invoiceVAT + CDbl(Unformat_Money(pData(COL_215.C_INV_VAT_AMT)))
         receiveW = receiveW + CDbl(Unformat_Money(pData(COL_215.C_RV_W_AMT)))
         receiveC = receiveC + CDbl(Unformat_Money(pData(COL_215.C_RV_C_AMT)))
         receiveV = receiveV + CDbl(Unformat_Money(pData(COL_215.C_RV_V_AMT)))
         receiveO = receiveO + CDbl(Unformat_Money(pData(COL_215.C_RV_O_AMT)))
         receiveS = receiveS + CDbl(Unformat_Money(pData(COL_215.C_RV_S_AMT)))
'         receiveVAT = receiveVAT + CDbl(Unformat_Money(pData(COL_215.C_RV_VAT_AMT)))
         remainW = remainW + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_W_AMT)))
         remainC = remainC + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_C_AMT)))
         remainV = remainV + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_V_AMT)))
         remainO = remainO + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_O_AMT)))
         remainS = remainS + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_S_AMT)))
'         remainVAT = remainVAT + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_VAT_AMT)))
         invoiceAmt = invoiceAmt + CDbl(Unformat_Money(pData(COL_215.C_TOT_INV_AMT)))
         receiveAmt = receiveAmt + CDbl(Unformat_Money(pData(COL_215.C_TOT_RV_AMT)))
         remainAmt = remainAmt + CDbl(Unformat_Money(pData(COL_215.C_TOT_REMAIN_AMT)))
                                 
         ' เก็บค่าผลรวมตาม Task
         invTaskW = invTaskW + CDbl(Unformat_Money(pData(COL_215.C_INV_W_AMT)))
         invTaskC = invTaskC + CDbl(Unformat_Money(pData(COL_215.C_INV_C_AMT)))
         invTaskV = invTaskV + CDbl(Unformat_Money(pData(COL_215.C_INV_V_AMT)))
         invTaskO = invTaskO + CDbl(Unformat_Money(pData(COL_215.C_INV_O_AMT)))
         invTaskS = invTaskS + CDbl(Unformat_Money(pData(COL_215.C_INV_S_AMT)))
'         invoiceVAT = invoiceVAT + CDbl(Unformat_Money(pData(COL_215.C_INV_VAT_AMT)))
         recTaskW = recTaskW + CDbl(Unformat_Money(pData(COL_215.C_RV_W_AMT)))
         recTaskC = recTaskC + CDbl(Unformat_Money(pData(COL_215.C_RV_C_AMT)))
         recTaskV = recTaskV + CDbl(Unformat_Money(pData(COL_215.C_RV_V_AMT)))
         recTaskO = recTaskO + CDbl(Unformat_Money(pData(COL_215.C_RV_O_AMT)))
         recTaskS = recTaskS + CDbl(Unformat_Money(pData(COL_215.C_RV_S_AMT)))
'         receiveVAT = receiveVAT + CDbl(Unformat_Money(pData(COL_215.C_RV_VAT_AMT)))
         remainTaskW = remainTaskW + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_W_AMT)))
         remainTaskC = remainTaskC + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_C_AMT)))
         remainTaskV = remainTaskV + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_V_AMT)))
         remainTaskO = remainTaskO + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_O_AMT)))
         remainTaskS = remainTaskS + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_S_AMT)))
'         remainVAT = remainVAT + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_VAT_AMT)))
         invTaskAmt = invTaskAmt + CDbl(Unformat_Money(pData(COL_215.C_TOT_INV_AMT)))
         recTaskAmt = recTaskAmt + CDbl(Unformat_Money(pData(COL_215.C_TOT_RV_AMT)))
         remainTaskAmt = remainTaskAmt + CDbl(Unformat_Money(pData(COL_215.C_TOT_REMAIN_AMT)))
         
           'รวมทั้งสิ้น
         totalInvW = totalInvW + CDbl(Unformat_Money(pData(COL_215.C_INV_W_AMT)))
         totalInvC = totalInvC + CDbl(Unformat_Money(pData(COL_215.C_INV_C_AMT)))
         totalInvV = totalInvV + CDbl(Unformat_Money(pData(COL_215.C_INV_V_AMT)))
         totalInvO = totalInvO + CDbl(Unformat_Money(pData(COL_215.C_INV_O_AMT)))
         totalInvS = totalInvS + CDbl(Unformat_Money(pData(COL_215.C_INV_S_AMT)))
'         totalInvVAT = totalInvVAT + invoiceVAT
         totalRvW = totalRvW + CDbl(Unformat_Money(pData(COL_215.C_RV_W_AMT)))
         totalRvC = totalRvC + CDbl(Unformat_Money(pData(COL_215.C_RV_C_AMT)))
         totalRvV = totalRvV + CDbl(Unformat_Money(pData(COL_215.C_RV_V_AMT)))
         totalRvO = totalRvO + CDbl(Unformat_Money(pData(COL_215.C_RV_O_AMT)))
         totalRvS = totalRvS + CDbl(Unformat_Money(pData(COL_215.C_RV_S_AMT)))
'         totalRvVAT = totalRvVAT + receiveVAT
         totalRemainW = totalRemainW + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_W_AMT)))
         totalRemainC = totalRemainC + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_C_AMT)))
         totalRemainV = totalRemainV + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_V_AMT)))
         totalRemainO = totalRemainO + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_O_AMT)))
         totalRemainS = totalRemainS + CDbl(Unformat_Money(pData(COL_215.C_REMAIN_S_AMT)))
'         totalRemainVAT = totalRemainVAT + remainVAT
         totalInvoice = totalInvoice + CDbl(Unformat_Money(pData(COL_215.C_TOT_INV_AMT)))
         totalReceive = totalReceive + CDbl(Unformat_Money(pData(COL_215.C_TOT_RV_AMT)))
         totalRemain = totalRemain + CDbl(Unformat_Money(pData(COL_215.C_TOT_REMAIN_AMT)))
         oldOrgParent = newOrgParent
         oldOrgTask = newOrgTask
         mArray.Add pData
   Next i
   
   ' ผลรวมของรายการสุดท้าย รวมตาม Pool
   pData(COL_215.C_ORG_CODE) = ""
   pData(COL_215.C_ORG_NAME) = "รวม"
   pData(COL_215.C_INV_W_AMT) = Format_Money(str(invoiceW))
   pData(COL_215.C_RV_W_AMT) = Format_Money(str(receiveW))
   pData(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainW))
   pData(COL_215.C_INV_C_AMT) = Format_Money(str(invoiceC))
   pData(COL_215.C_RV_C_AMT) = Format_Money(str(receiveC))
   pData(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainC))
   pData(COL_215.C_INV_V_AMT) = Format_Money(str(invoiceV))
   pData(COL_215.C_RV_V_AMT) = Format_Money(str(receiveV))
   pData(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainV))
   pData(COL_215.C_INV_O_AMT) = Format_Money(str(invoiceO))
   pData(COL_215.C_RV_O_AMT) = Format_Money(str(receiveO))
   pData(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainO))
   pData(COL_215.C_INV_S_AMT) = Format_Money(str(invoiceS))
   pData(COL_215.C_RV_S_AMT) = Format_Money(str(receiveS))
   pData(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainS))
   pData(COL_215.C_TOT_INV_AMT) = Format_Money(str(invoiceAmt))
   pData(COL_215.C_TOT_RV_AMT) = Format_Money(str(receiveAmt))
   pData(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainAmt))
   mArray.Add pData
   
   'รวมตาม Task
    pData(COL_215.C_ORG_CODE) = ""
    pData(COL_215.C_ORG_NAME) = "รวม" & newOrgTask
    pData(COL_215.C_INV_W_AMT) = Format_Money(str(invTaskW))
    pData(COL_215.C_RV_W_AMT) = Format_Money(str(recTaskW))
    pData(COL_215.C_REMAIN_W_AMT) = Format_Money(str(remainTaskW))
    pData(COL_215.C_INV_C_AMT) = Format_Money(str(invTaskC))
    pData(COL_215.C_RV_C_AMT) = Format_Money(str(recTaskC))
    pData(COL_215.C_REMAIN_C_AMT) = Format_Money(str(remainTaskC))
    pData(COL_215.C_INV_V_AMT) = Format_Money(str(invTaskV))
    pData(COL_215.C_RV_V_AMT) = Format_Money(str(recTaskV))
    pData(COL_215.C_REMAIN_V_AMT) = Format_Money(str(remainTaskV))
    pData(COL_215.C_INV_O_AMT) = Format_Money(str(invTaskO))
    pData(COL_215.C_RV_O_AMT) = Format_Money(str(recTaskO))
    pData(COL_215.C_REMAIN_O_AMT) = Format_Money(str(remainTaskO))
    pData(COL_215.C_INV_S_AMT) = Format_Money(str(invTaskS))
    pData(COL_215.C_RV_S_AMT) = Format_Money(str(recTaskS))
    pData(COL_215.C_REMAIN_S_AMT) = Format_Money(str(remainTaskS))
    pData(COL_215.C_TOT_INV_AMT) = Format_Money(str(invTaskAmt))
    pData(COL_215.C_TOT_RV_AMT) = Format_Money(str(recTaskAmt))
    pData(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(remainTaskAmt))
    mArray.Add pData
         
   ' ผลรวมทั้งสิ้น
   pData(COL_215.C_ORG_CODE) = ""
   pData(COL_215.C_ORG_NAME) = "รวมทั้งสิ้น"
   pData(COL_215.C_INV_W_AMT) = Format_Money(str(totalInvW))
   pData(COL_215.C_RV_W_AMT) = Format_Money(str(totalRvW))
   pData(COL_215.C_REMAIN_W_AMT) = Format_Money(str(totalRemainW))
   pData(COL_215.C_INV_C_AMT) = Format_Money(str(totalInvC))
   pData(COL_215.C_RV_C_AMT) = Format_Money(str(totalRvC))
   pData(COL_215.C_REMAIN_C_AMT) = Format_Money(str(totalRemainC))
   pData(COL_215.C_INV_V_AMT) = Format_Money(str(totalInvV))
   pData(COL_215.C_RV_V_AMT) = Format_Money(str(totalRvV))
   pData(COL_215.C_REMAIN_V_AMT) = Format_Money(str(totalRemainV))
   pData(COL_215.C_INV_O_AMT) = Format_Money(str(totalInvO))
   pData(COL_215.C_RV_O_AMT) = Format_Money(str(totalRvO))
   pData(COL_215.C_REMAIN_O_AMT) = Format_Money(str(totalRemainO))
   pData(COL_215.C_INV_S_AMT) = Format_Money(str(totalInvS))
   pData(COL_215.C_RV_S_AMT) = Format_Money(str(totalRvS))
   pData(COL_215.C_REMAIN_S_AMT) = Format_Money(str(totalRemainS))
   pData(COL_215.C_TOT_INV_AMT) = Format_Money(str(totalInvoice))
   pData(COL_215.C_TOT_RV_AMT) = Format_Money(str(totalReceive))
   pData(COL_215.C_TOT_REMAIN_AMT) = Format_Money(str(totalRemain))
   mArray.Add pData
   
   A2_RepACCR215 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_RepACCR215")
   err.Raise gErrhandler.LastErrNo, "A2_RepACCR215", gErrhandler.LastErrMsg
End Function

Private Function A2_RepACCR216(ByRef mArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   
   Dim rcode As Long
   Dim pSASD As Long
   Dim rowCount As Long
   Dim i As Long
   Dim pData(0 To COL_216.C_COUNT) As String
   Dim cls As clsPipeData
   
   Dim oldOrgParent  As String
   Dim newOrgParent As String
   Dim oldOrgTask As String
   Dim newOrgTask As String
   Dim rentMonthType As String
   
   Dim pRenterType As String
   Dim pMonthFrom As String
   Dim pMonthTo As String
   Dim pRentYyyyMmFr As String
   Dim pRentYyyyMmTo As String
   
   Dim inv_amt(1 To 12)   As Double   ' แจ้งหนี้
   Dim rv_amt(1 To 12)   As Double     ' รับเงิน
   Dim dif_amt(1 To 12)   As Double    ' ผลต่าง
     ' column รวม
   Dim tot_inv_amt  As Double
   Dim tot_rv_amt  As Double
   Dim tot_dif_amt  As Double
  ' รวมตามประเภทหน่งยงาน
   Dim task_inv_amt(1 To 12)   As Double
   Dim task_rv_amt(1 To 12)   As Double
   Dim task_dif_amt(1 To 12)   As Double
   Dim tot_task_inv_amt  As Double
   Dim tot_task_rv_amt  As Double
   Dim tot_task_dif_amt  As Double
   ' รวมทั้งสิ้น
   Dim tot_invoice(1 To 12)  As Double
   Dim tot_receive(1 To 12)   As Double
   Dim tot_diffrence(1 To 12)  As Double
   Dim invoice_amount  As Double
   Dim receive_amount  As Double
   Dim diffrence_amount  As Double
   
   A2_RepACCR216 = False

   ' clear variable
   oldOrgParent = ""
   newOrgParent = ""
   oldOrgTask = ""
   newOrgTask = ""
   tot_inv_amt = 0
   tot_rv_amt = 0
   tot_dif_amt = 0
   tot_task_inv_amt = 0
   tot_task_rv_amt = 0
   tot_task_dif_amt = 0
   invoice_amount = 0
   receive_amount = 0
   diffrence_amount = 0
   If Not ClearArray(inv_amt) Then GoTo BEFORE_EXIT
   If Not ClearArray(rv_amt) Then GoTo BEFORE_EXIT
   If Not ClearArray(dif_amt) Then GoTo BEFORE_EXIT
   If Not ClearArray(task_inv_amt) Then GoTo BEFORE_EXIT
   If Not ClearArray(task_inv_amt) Then GoTo BEFORE_EXIT
   If Not ClearArray(task_rv_amt) Then GoTo BEFORE_EXIT
   If Not ClearArray(task_dif_amt) Then GoTo BEFORE_EXIT
   If Not ClearArray(tot_invoice) Then GoTo BEFORE_EXIT
   If Not ClearArray(tot_receive) Then GoTo BEFORE_EXIT
   If Not ClearArray(tot_diffrence) Then GoTo BEFORE_EXIT

   pRenterType = GetRenterTypeCode(cboType(5).Text)
   If cboMonth(7).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(7), pMonthFrom)
      pMonthFrom = Format$(val(pMonthFrom), "00")
      pRentYyyyMmFr = Trim(txtRentYear(4).Text) & pMonthFrom
   End If
   
   If cboMonth(8).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(8), pMonthTo)
      pMonthTo = Format$(val(pMonthTo), "00")
      pRentYyyyMmTo = Trim(txtRentYear(5).Text) & pMonthTo
   End If

   If cboRentMMType.Text = "ค่าเช่าประจำเดือนตามการใช้งาน" Then
      rentMonthType = "E"
   ElseIf cboRentMMType.Text = "ค่าเช่าประจำเดือนตามวันที่หนังสือ" Then
      rentMonthType = "A"
   Else
      rentMonthType = ""
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear215.Text) Then GoTo BEFORE_EXIT

   If mskOrg(13).Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(mskOrg(13).Text)) Then GoTo BEFORE_EXIT
   End If
   
     If mskOrg(14).Text <> gConstOrgFormat Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mskOrg(14).Text)) Then GoTo BEFORE_EXIT
   End If

   If mskDate(10).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", DateDMY2YMD(mskDate(10).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", DateDMY2YMD(mskDate(11).Text)) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH_TYPE", rentMonthType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_FR", pRentYyyyMmFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEAR_MONTH_TO", pRentYyyyMmTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", pRenterType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", txtRenterCode(9).Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", txtRenterCode(10).Text) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_RepACCR216", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set mArray = New CgrdArray
   Call mArray.Init(COL_216.C_COUNT)
'
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL_216.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL_216.C_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(COL_216.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL_216.C_INV_AMT_10, "INV_AMT_10")
   Call cls.SetValue(COL_216.C_RV_AMT_10, "RV_AMT_10")
   Call cls.SetValue(COL_216.C_DIF_AMT_10, "DIF_AMT_10")
   Call cls.SetValue(COL_216.C_INV_AMT_11, "INV_AMT_11")
   Call cls.SetValue(COL_216.C_RV_AMT_11, "RV_AMT_11")
   Call cls.SetValue(COL_216.C_DIF_AMT_11, "DIF_AMT_11")
   Call cls.SetValue(COL_216.C_INV_AMT_12, "INV_AMT_12")
   Call cls.SetValue(COL_216.C_RV_AMT_12, "RV_AMT_12")
   Call cls.SetValue(COL_216.C_DIF_AMT_12, "DIF_AMT_12")
   Call cls.SetValue(COL_216.C_INV_AMT_01, "INV_AMT_01")
   Call cls.SetValue(COL_216.C_RV_AMT_01, "RV_AMT_01")
   Call cls.SetValue(COL_216.C_DIF_AMT_01, "DIF_AMT_01")
   Call cls.SetValue(COL_216.C_INV_AMT_02, "INV_AMT_02")
   Call cls.SetValue(COL_216.C_RV_AMT_02, "RV_AMT_02")
   Call cls.SetValue(COL_216.C_DIF_AMT_02, "DIF_AMT_02")
   Call cls.SetValue(COL_216.C_INV_AMT_03, "INV_AMT_03")
   Call cls.SetValue(COL_216.C_RV_AMT_03, "RV_AMT_03")
   Call cls.SetValue(COL_216.C_DIF_AMT_03, "DIF_AMT_03")
   Call cls.SetValue(COL_216.C_INV_AMT_04, "INV_AMT_04")
   Call cls.SetValue(COL_216.C_RV_AMT_04, "RV_AMT_04")
   Call cls.SetValue(COL_216.C_DIF_AMT_04, "DIF_AMT_04")
   Call cls.SetValue(COL_216.C_INV_AMT_05, "INV_AMT_05")
   Call cls.SetValue(COL_216.C_RV_AMT_05, "RV_AMT_05")
   Call cls.SetValue(COL_216.C_DIF_AMT_05, "DIF_AMT_05")
   Call cls.SetValue(COL_216.C_INV_AMT_06, "INV_AMT_06")
   Call cls.SetValue(COL_216.C_RV_AMT_06, "RV_AMT_06")
   Call cls.SetValue(COL_216.C_DIF_AMT_06, "DIF_AMT_06")
   Call cls.SetValue(COL_216.C_INV_AMT_07, "INV_AMT_07")
   Call cls.SetValue(COL_216.C_RV_AMT_07, "RV_AMT_07")
   Call cls.SetValue(COL_216.C_DIF_AMT_07, "DIF_AMT_07")
   Call cls.SetValue(COL_216.C_INV_AMT_08, "INV_AMT_08")
   Call cls.SetValue(COL_216.C_RV_AMT_08, "RV_AMT_08")
   Call cls.SetValue(COL_216.C_DIF_AMT_08, "DIF_AMT_08")
   Call cls.SetValue(COL_216.C_INV_AMT_09, "INV_AMT_09")
   Call cls.SetValue(COL_216.C_RV_AMT_09, "RV_AMT_09")
   Call cls.SetValue(COL_216.C_DIF_AMT_09, "DIF_AMT_09")
   Call cls.SetValue(COL_216.C_TOT_INV_AMT, "TOT_INV_AMT ")
   Call cls.SetValue(COL_216.C_TOT_RV_AMT, "TOT_RV_AMT")
   Call cls.SetValue(COL_216.C_TOT_DIF_AMT, "TOT_DIF_AMT ")
   Call cls.SetValue(COL_216.C_ORG_PARENT_CODE, "ORG_PARENT_CODE")
   Call cls.SetValue(COL_216.C_ORG_TASK_NAME, "ORG_TASK_NAME")
      
   For i = 1 To rowCount

      newOrgParent = cls.GetValue(COL_216.C_ORG_PARENT_CODE)
      newOrgTask = cls.GetValue(COL_216.C_ORG_TASK_NAME)
      
      If i = 1 Then
         oldOrgParent = newOrgParent
         oldOrgTask = newOrgTask
      End If

     ' รวมตาม poll
      If newOrgParent <> oldOrgParent Then
         pData(COL_216.C_ORG_CODE) = ""
         pData(COL_216.C_ORG_NAME) = "รวม"
         pData(COL_216.C_INV_AMT_10) = Format_Money(str(inv_amt(10)))
         pData(COL_216.C_RV_AMT_10) = Format_Money(str(rv_amt(10)))
         pData(COL_216.C_DIF_AMT_10) = Format_Money(str(dif_amt(10)))
         pData(COL_216.C_INV_AMT_11) = Format_Money(str(inv_amt(11)))
         pData(COL_216.C_RV_AMT_11) = Format_Money(str(rv_amt(11)))
         pData(COL_216.C_DIF_AMT_11) = Format_Money(str(dif_amt(11)))
         pData(COL_216.C_INV_AMT_12) = Format_Money(str(inv_amt(12)))
         pData(COL_216.C_RV_AMT_12) = Format_Money(str(rv_amt(12)))
         pData(COL_216.C_DIF_AMT_12) = Format_Money(str(dif_amt(12)))
         pData(COL_216.C_INV_AMT_01) = Format_Money(str(inv_amt(1)))
         pData(COL_216.C_RV_AMT_01) = Format_Money(str(rv_amt(1)))
         pData(COL_216.C_DIF_AMT_01) = Format_Money(str(dif_amt(1)))
         pData(COL_216.C_INV_AMT_02) = Format_Money(str(inv_amt(2)))
         pData(COL_216.C_RV_AMT_02) = Format_Money(str(rv_amt(2)))
         pData(COL_216.C_DIF_AMT_02) = Format_Money(str(dif_amt(2)))
         pData(COL_216.C_INV_AMT_03) = Format_Money(str(inv_amt(3)))
         pData(COL_216.C_RV_AMT_03) = Format_Money(str(rv_amt(3)))
         pData(COL_216.C_DIF_AMT_03) = Format_Money(str(dif_amt(3)))
         pData(COL_216.C_INV_AMT_04) = Format_Money(str(inv_amt(4)))
         pData(COL_216.C_RV_AMT_04) = Format_Money(str(rv_amt(4)))
         pData(COL_216.C_DIF_AMT_04) = Format_Money(str(dif_amt(4)))
         pData(COL_216.C_INV_AMT_05) = Format_Money(str(inv_amt(5)))
         pData(COL_216.C_RV_AMT_05) = Format_Money(str(rv_amt(5)))
         pData(COL_216.C_DIF_AMT_05) = Format_Money(str(dif_amt(5)))
         pData(COL_216.C_INV_AMT_06) = Format_Money(str(inv_amt(6)))
         pData(COL_216.C_RV_AMT_06) = Format_Money(str(rv_amt(6)))
         pData(COL_216.C_DIF_AMT_06) = Format_Money(str(dif_amt(6)))
         pData(COL_216.C_INV_AMT_07) = Format_Money(str(inv_amt(7)))
         pData(COL_216.C_RV_AMT_07) = Format_Money(str(rv_amt(7)))
         pData(COL_216.C_DIF_AMT_07) = Format_Money(str(dif_amt(7)))
         pData(COL_216.C_INV_AMT_08) = Format_Money(str(inv_amt(8)))
         pData(COL_216.C_RV_AMT_08) = Format_Money(str(rv_amt(8)))
         pData(COL_216.C_DIF_AMT_08) = Format_Money(str(dif_amt(8)))
         pData(COL_216.C_INV_AMT_09) = Format_Money(str(inv_amt(9)))
         pData(COL_216.C_RV_AMT_09) = Format_Money(str(rv_amt(9)))
         pData(COL_216.C_DIF_AMT_09) = Format_Money(str(dif_amt(9)))
         pData(COL_216.C_TOT_INV_AMT) = Format_Money(str(tot_inv_amt))
         pData(COL_216.C_TOT_RV_AMT) = Format_Money(str(tot_rv_amt))
         pData(COL_216.C_TOT_DIF_AMT) = Format_Money(str(tot_dif_amt))
         mArray.Add pData
         
         tot_inv_amt = 0
         tot_rv_amt = 0
         tot_dif_amt = 0
         If Not ClearArray(inv_amt) Then GoTo BEFORE_EXIT
         If Not ClearArray(rv_amt) Then GoTo BEFORE_EXIT
         If Not ClearArray(dif_amt) Then GoTo BEFORE_EXIT
      End If
      
      ' รวมตาม org task
      If newOrgTask <> oldOrgTask Then
         pData(COL_216.C_ORG_CODE) = ""
         pData(COL_216.C_ORG_NAME) = "รวม" & oldOrgTask
         pData(COL_216.C_INV_AMT_10) = Format_Money(str(task_inv_amt(10)))
         pData(COL_216.C_RV_AMT_10) = Format_Money(str(task_rv_amt(10)))
         pData(COL_216.C_DIF_AMT_10) = Format_Money(str(task_dif_amt(10)))
         pData(COL_216.C_INV_AMT_11) = Format_Money(str(task_inv_amt(11)))
         pData(COL_216.C_RV_AMT_11) = Format_Money(str(task_rv_amt(11)))
         pData(COL_216.C_DIF_AMT_11) = Format_Money(str(task_dif_amt(11)))
         pData(COL_216.C_INV_AMT_12) = Format_Money(str(task_inv_amt(12)))
         pData(COL_216.C_RV_AMT_12) = Format_Money(str(task_rv_amt(12)))
         pData(COL_216.C_DIF_AMT_12) = Format_Money(str(task_dif_amt(12)))
         pData(COL_216.C_INV_AMT_01) = Format_Money(str(task_inv_amt(1)))
         pData(COL_216.C_RV_AMT_01) = Format_Money(str(task_rv_amt(1)))
         pData(COL_216.C_DIF_AMT_01) = Format_Money(str(task_dif_amt(1)))
         pData(COL_216.C_INV_AMT_02) = Format_Money(str(task_inv_amt(2)))
         pData(COL_216.C_RV_AMT_02) = Format_Money(str(task_rv_amt(2)))
         pData(COL_216.C_DIF_AMT_02) = Format_Money(str(task_dif_amt(2)))
         pData(COL_216.C_INV_AMT_03) = Format_Money(str(task_inv_amt(3)))
         pData(COL_216.C_RV_AMT_03) = Format_Money(str(task_rv_amt(3)))
         pData(COL_216.C_DIF_AMT_03) = Format_Money(str(task_dif_amt(3)))
         pData(COL_216.C_INV_AMT_04) = Format_Money(str(task_inv_amt(4)))
         pData(COL_216.C_RV_AMT_04) = Format_Money(str(task_rv_amt(4)))
         pData(COL_216.C_DIF_AMT_04) = Format_Money(str(task_dif_amt(4)))
         pData(COL_216.C_INV_AMT_05) = Format_Money(str(task_inv_amt(5)))
         pData(COL_216.C_RV_AMT_05) = Format_Money(str(task_rv_amt(5)))
         pData(COL_216.C_DIF_AMT_05) = Format_Money(str(task_dif_amt(5)))
         pData(COL_216.C_INV_AMT_06) = Format_Money(str(task_inv_amt(6)))
         pData(COL_216.C_RV_AMT_06) = Format_Money(str(task_rv_amt(6)))
         pData(COL_216.C_DIF_AMT_06) = Format_Money(str(task_dif_amt(6)))
         pData(COL_216.C_INV_AMT_07) = Format_Money(str(task_inv_amt(7)))
         pData(COL_216.C_RV_AMT_07) = Format_Money(str(task_rv_amt(7)))
         pData(COL_216.C_DIF_AMT_07) = Format_Money(str(task_dif_amt(7)))
         pData(COL_216.C_INV_AMT_08) = Format_Money(str(task_inv_amt(8)))
         pData(COL_216.C_RV_AMT_08) = Format_Money(str(task_rv_amt(8)))
         pData(COL_216.C_DIF_AMT_08) = Format_Money(str(task_dif_amt(8)))
         pData(COL_216.C_INV_AMT_09) = Format_Money(str(task_inv_amt(9)))
         pData(COL_216.C_RV_AMT_09) = Format_Money(str(task_rv_amt(9)))
         pData(COL_216.C_DIF_AMT_09) = Format_Money(str(task_dif_amt(9)))
         pData(COL_216.C_TOT_INV_AMT) = Format_Money(str(tot_task_inv_amt))
         pData(COL_216.C_TOT_RV_AMT) = Format_Money(str(tot_task_rv_amt))
         pData(COL_216.C_TOT_DIF_AMT) = Format_Money(str(tot_task_dif_amt))
         mArray.Add pData
         
         tot_task_inv_amt = 0
         tot_task_rv_amt = 0
         tot_task_dif_amt = 0
         If Not ClearArray(task_inv_amt) Then GoTo BEFORE_EXIT
         If Not ClearArray(task_rv_amt) Then GoTo BEFORE_EXIT
         If Not ClearArray(task_dif_amt) Then GoTo BEFORE_EXIT
      End If

         pData(COL_216.C_ORG_CODE) = cls.GetValue(COL_216.C_ORG_CODE)
         pData(COL_216.C_ORG_NAME) = cls.GetValue(COL_216.C_ORG_NAME)
         pData(COL_216.C_INV_AMT_10) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_10))
         pData(COL_216.C_RV_AMT_10) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_10))
         pData(COL_216.C_DIF_AMT_10) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_10))
         pData(COL_216.C_INV_AMT_11) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_11))
         pData(COL_216.C_RV_AMT_11) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_11))
         pData(COL_216.C_DIF_AMT_11) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_11))
         pData(COL_216.C_INV_AMT_12) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_12))
         pData(COL_216.C_RV_AMT_12) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_12))
         pData(COL_216.C_DIF_AMT_12) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_12))
         pData(COL_216.C_INV_AMT_01) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_01))
         pData(COL_216.C_RV_AMT_01) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_01))
         pData(COL_216.C_DIF_AMT_01) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_01))
         pData(COL_216.C_INV_AMT_02) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_02))
         pData(COL_216.C_RV_AMT_02) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_02))
         pData(COL_216.C_DIF_AMT_02) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_02))
         pData(COL_216.C_INV_AMT_03) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_03))
         pData(COL_216.C_RV_AMT_03) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_03))
         pData(COL_216.C_DIF_AMT_03) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_03))
         pData(COL_216.C_INV_AMT_04) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_04))
         pData(COL_216.C_RV_AMT_04) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_04))
         pData(COL_216.C_DIF_AMT_04) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_04))
         pData(COL_216.C_INV_AMT_05) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_05))
         pData(COL_216.C_RV_AMT_05) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_05))
         pData(COL_216.C_DIF_AMT_05) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_05))
         pData(COL_216.C_INV_AMT_06) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_06))
         pData(COL_216.C_RV_AMT_06) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_06))
         pData(COL_216.C_DIF_AMT_06) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_06))
         pData(COL_216.C_INV_AMT_07) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_07))
         pData(COL_216.C_RV_AMT_07) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_07))
         pData(COL_216.C_DIF_AMT_07) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_07))
         pData(COL_216.C_INV_AMT_08) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_08))
         pData(COL_216.C_RV_AMT_08) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_08))
         pData(COL_216.C_DIF_AMT_08) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_08))
         pData(COL_216.C_INV_AMT_09) = Format_Money(cls.GetValue(COL_216.C_INV_AMT_09))
         pData(COL_216.C_RV_AMT_09) = Format_Money(cls.GetValue(COL_216.C_RV_AMT_09))
         pData(COL_216.C_DIF_AMT_09) = Format_Money(cls.GetValue(COL_216.C_DIF_AMT_09))
         pData(COL_216.C_TOT_INV_AMT) = Format_Money(cls.GetValue(COL_216.C_TOT_INV_AMT))
         pData(COL_216.C_TOT_RV_AMT) = Format_Money(cls.GetValue(COL_216.C_TOT_RV_AMT))
         pData(COL_216.C_TOT_DIF_AMT) = Format_Money(cls.GetValue(COL_216.C_TOT_DIF_AMT))

         ' เก็บค่าผลรวมตาม poll
         tot_inv_amt = tot_inv_amt + CDbl(Unformat_Money(pData(COL_216.C_TOT_INV_AMT)))
         tot_rv_amt = tot_rv_amt + CDbl(Unformat_Money(pData(COL_216.C_TOT_RV_AMT)))
         tot_dif_amt = tot_dif_amt + CDbl(Unformat_Money(pData(COL_216.C_TOT_DIF_AMT)))
         inv_amt(1) = inv_amt(1) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_01)))
         inv_amt(2) = inv_amt(2) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_02)))
         inv_amt(3) = inv_amt(3) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_03)))
         inv_amt(4) = inv_amt(4) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_04)))
         inv_amt(5) = inv_amt(5) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_05)))
         inv_amt(6) = inv_amt(6) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_06)))
         inv_amt(7) = inv_amt(7) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_07)))
         inv_amt(8) = inv_amt(8) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_08)))
         inv_amt(9) = inv_amt(9) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_09)))
         inv_amt(10) = inv_amt(10) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_10)))
         inv_amt(11) = inv_amt(11) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_11)))
         inv_amt(12) = inv_amt(12) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_12)))
         rv_amt(1) = rv_amt(1) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_01)))
         rv_amt(2) = rv_amt(2) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_02)))
         rv_amt(3) = rv_amt(3) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_03)))
         rv_amt(4) = rv_amt(4) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_04)))
         rv_amt(5) = rv_amt(5) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_05)))
         rv_amt(6) = rv_amt(6) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_06)))
         rv_amt(7) = rv_amt(7) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_07)))
         rv_amt(8) = rv_amt(8) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_08)))
         rv_amt(9) = rv_amt(9) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_09)))
         rv_amt(10) = rv_amt(10) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_10)))
         rv_amt(11) = rv_amt(11) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_11)))
         rv_amt(12) = rv_amt(12) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_12)))
         dif_amt(1) = dif_amt(1) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_01)))
         dif_amt(2) = dif_amt(2) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_02)))
         dif_amt(3) = dif_amt(3) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_03)))
         dif_amt(4) = dif_amt(4) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_04)))
         dif_amt(5) = dif_amt(5) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_05)))
         dif_amt(6) = dif_amt(6) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_06)))
         dif_amt(7) = dif_amt(7) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_07)))
         dif_amt(8) = dif_amt(8) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_08)))
         dif_amt(9) = dif_amt(9) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_09)))
         dif_amt(10) = dif_amt(10) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_10)))
         dif_amt(11) = dif_amt(11) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_11)))
         dif_amt(12) = dif_amt(12) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_12)))
         
         ' เก็บค่าผลรวมตาม org task
         tot_task_inv_amt = tot_task_inv_amt + CDbl(Unformat_Money(pData(COL_216.C_TOT_INV_AMT)))
         tot_task_rv_amt = tot_task_rv_amt + CDbl(Unformat_Money(pData(COL_216.C_TOT_RV_AMT)))
         tot_task_dif_amt = tot_task_dif_amt + CDbl(Unformat_Money(pData(COL_216.C_TOT_DIF_AMT)))
         task_inv_amt(1) = task_inv_amt(1) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_01)))
         task_inv_amt(2) = task_inv_amt(2) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_02)))
         task_inv_amt(3) = task_inv_amt(3) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_03)))
         task_inv_amt(4) = task_inv_amt(4) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_04)))
         task_inv_amt(5) = task_inv_amt(5) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_05)))
         task_inv_amt(6) = task_inv_amt(6) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_06)))
         task_inv_amt(7) = task_inv_amt(7) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_07)))
         task_inv_amt(8) = task_inv_amt(8) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_08)))
         task_inv_amt(9) = task_inv_amt(9) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_09)))
         task_inv_amt(10) = task_inv_amt(10) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_10)))
         task_inv_amt(11) = task_inv_amt(11) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_11)))
         task_inv_amt(12) = task_inv_amt(12) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_12)))
         task_rv_amt(1) = task_rv_amt(1) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_01)))
         task_rv_amt(2) = task_rv_amt(2) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_02)))
         task_rv_amt(3) = task_rv_amt(3) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_03)))
         task_rv_amt(4) = task_rv_amt(4) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_04)))
         task_rv_amt(5) = task_rv_amt(5) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_05)))
         task_rv_amt(6) = task_rv_amt(6) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_06)))
         task_rv_amt(7) = task_rv_amt(7) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_07)))
         task_rv_amt(8) = task_rv_amt(8) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_08)))
         task_rv_amt(9) = task_rv_amt(9) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_09)))
         task_rv_amt(10) = task_rv_amt(10) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_10)))
         task_rv_amt(11) = task_rv_amt(11) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_11)))
         task_rv_amt(12) = task_rv_amt(12) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_12)))
         task_dif_amt(1) = task_dif_amt(1) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_01)))
         task_dif_amt(2) = task_dif_amt(2) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_02)))
         task_dif_amt(3) = task_dif_amt(3) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_03)))
         task_dif_amt(4) = task_dif_amt(4) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_04)))
         task_dif_amt(5) = task_dif_amt(5) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_05)))
         task_dif_amt(6) = task_dif_amt(6) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_06)))
         task_dif_amt(7) = task_dif_amt(7) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_07)))
         task_dif_amt(8) = task_dif_amt(8) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_08)))
         task_dif_amt(9) = task_dif_amt(9) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_09)))
         task_dif_amt(10) = task_dif_amt(10) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_10)))
         task_dif_amt(11) = task_dif_amt(11) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_11)))
         task_dif_amt(12) = task_dif_amt(12) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_12)))

           'รวมทั้งสิ้น
         invoice_amount = invoice_amount + CDbl(Unformat_Money(pData(COL_216.C_TOT_INV_AMT)))
         receive_amount = receive_amount + CDbl(Unformat_Money(pData(COL_216.C_TOT_RV_AMT)))
         diffrence_amount = diffrence_amount + CDbl(Unformat_Money(pData(COL_216.C_TOT_DIF_AMT)))
         tot_invoice(1) = tot_invoice(1) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_01)))
         tot_invoice(2) = tot_invoice(2) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_02)))
         tot_invoice(3) = tot_invoice(3) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_03)))
         tot_invoice(4) = tot_invoice(4) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_04)))
         tot_invoice(5) = tot_invoice(5) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_05)))
         tot_invoice(6) = tot_invoice(6) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_06)))
         tot_invoice(7) = tot_invoice(7) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_07)))
         tot_invoice(8) = tot_invoice(8) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_08)))
         tot_invoice(9) = tot_invoice(9) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_09)))
         tot_invoice(10) = tot_invoice(10) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_10)))
         tot_invoice(11) = tot_invoice(11) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_11)))
         tot_invoice(12) = tot_invoice(12) + CDbl(Unformat_Money(pData(COL_216.C_INV_AMT_12)))
         tot_receive(1) = tot_receive(1) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_01)))
         tot_receive(2) = tot_receive(2) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_02)))
         tot_receive(3) = tot_receive(3) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_03)))
         tot_receive(4) = tot_receive(4) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_04)))
         tot_receive(5) = tot_receive(5) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_05)))
         tot_receive(6) = tot_receive(6) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_06)))
         tot_receive(7) = tot_receive(7) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_07)))
         tot_receive(8) = tot_receive(8) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_08)))
         tot_receive(9) = tot_receive(9) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_09)))
         tot_receive(10) = tot_receive(10) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_10)))
         tot_receive(11) = tot_receive(11) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_11)))
         tot_receive(12) = tot_receive(12) + CDbl(Unformat_Money(pData(COL_216.C_RV_AMT_12)))
         tot_diffrence(1) = tot_diffrence(1) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_01)))
         tot_diffrence(2) = tot_diffrence(2) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_02)))
         tot_diffrence(3) = tot_diffrence(3) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_03)))
         tot_diffrence(4) = tot_diffrence(4) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_04)))
         tot_diffrence(5) = tot_diffrence(5) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_05)))
         tot_diffrence(6) = tot_diffrence(6) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_06)))
         tot_diffrence(7) = tot_diffrence(7) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_07)))
         tot_diffrence(8) = tot_diffrence(8) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_08)))
         tot_diffrence(9) = tot_diffrence(9) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_09)))
         tot_diffrence(10) = tot_diffrence(10) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_10)))
         tot_diffrence(11) = tot_diffrence(11) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_11)))
         tot_diffrence(12) = tot_diffrence(12) + CDbl(Unformat_Money(pData(COL_216.C_DIF_AMT_12)))
   
         oldOrgParent = newOrgParent
         oldOrgTask = newOrgTask
         mArray.Add pData
   Next i

         ' ผลรวมของรายการสุดท้าย
         pData(COL_216.C_ORG_CODE) = ""
         pData(COL_216.C_ORG_NAME) = "รวม"
         pData(COL_216.C_INV_AMT_10) = Format_Money(str(inv_amt(10)))
         pData(COL_216.C_RV_AMT_10) = Format_Money(str(rv_amt(10)))
         pData(COL_216.C_DIF_AMT_10) = Format_Money(str(dif_amt(10)))
         pData(COL_216.C_INV_AMT_11) = Format_Money(str(inv_amt(11)))
         pData(COL_216.C_RV_AMT_11) = Format_Money(str(rv_amt(11)))
         pData(COL_216.C_DIF_AMT_11) = Format_Money(str(dif_amt(11)))
         pData(COL_216.C_INV_AMT_12) = Format_Money(str(inv_amt(12)))
         pData(COL_216.C_RV_AMT_12) = Format_Money(str(rv_amt(12)))
         pData(COL_216.C_DIF_AMT_12) = Format_Money(str(dif_amt(12)))
         pData(COL_216.C_INV_AMT_01) = Format_Money(str(inv_amt(1)))
         pData(COL_216.C_RV_AMT_01) = Format_Money(str(rv_amt(1)))
         pData(COL_216.C_DIF_AMT_01) = Format_Money(str(dif_amt(1)))
         pData(COL_216.C_INV_AMT_02) = Format_Money(str(inv_amt(2)))
         pData(COL_216.C_RV_AMT_02) = Format_Money(str(rv_amt(2)))
         pData(COL_216.C_DIF_AMT_02) = Format_Money(str(dif_amt(2)))
         pData(COL_216.C_INV_AMT_03) = Format_Money(str(inv_amt(3)))
         pData(COL_216.C_RV_AMT_03) = Format_Money(str(rv_amt(3)))
         pData(COL_216.C_DIF_AMT_03) = Format_Money(str(dif_amt(3)))
         pData(COL_216.C_INV_AMT_04) = Format_Money(str(inv_amt(4)))
         pData(COL_216.C_RV_AMT_04) = Format_Money(str(rv_amt(4)))
         pData(COL_216.C_DIF_AMT_04) = Format_Money(str(dif_amt(4)))
         pData(COL_216.C_INV_AMT_05) = Format_Money(str(inv_amt(5)))
         pData(COL_216.C_RV_AMT_05) = Format_Money(str(rv_amt(5)))
         pData(COL_216.C_DIF_AMT_05) = Format_Money(str(dif_amt(5)))
         pData(COL_216.C_INV_AMT_06) = Format_Money(str(inv_amt(6)))
         pData(COL_216.C_RV_AMT_06) = Format_Money(str(rv_amt(6)))
         pData(COL_216.C_DIF_AMT_06) = Format_Money(str(dif_amt(6)))
         pData(COL_216.C_INV_AMT_07) = Format_Money(str(inv_amt(7)))
         pData(COL_216.C_RV_AMT_07) = Format_Money(str(rv_amt(7)))
         pData(COL_216.C_DIF_AMT_07) = Format_Money(str(dif_amt(7)))
         pData(COL_216.C_INV_AMT_08) = Format_Money(str(inv_amt(8)))
         pData(COL_216.C_RV_AMT_08) = Format_Money(str(rv_amt(8)))
         pData(COL_216.C_DIF_AMT_08) = Format_Money(str(dif_amt(8)))
         pData(COL_216.C_INV_AMT_09) = Format_Money(str(inv_amt(9)))
         pData(COL_216.C_RV_AMT_09) = Format_Money(str(rv_amt(9)))
         pData(COL_216.C_DIF_AMT_09) = Format_Money(str(dif_amt(9)))
         pData(COL_216.C_TOT_INV_AMT) = Format_Money(str(tot_inv_amt))
         pData(COL_216.C_TOT_RV_AMT) = Format_Money(str(tot_rv_amt))
         pData(COL_216.C_TOT_DIF_AMT) = Format_Money(str(tot_dif_amt))
         mArray.Add pData

         ' ผลรวมของ poll สุดท้าย
         pData(COL_216.C_ORG_CODE) = ""
         pData(COL_216.C_ORG_NAME) = "รวม" & oldOrgTask
         pData(COL_216.C_INV_AMT_10) = Format_Money(str(task_inv_amt(10)))
         pData(COL_216.C_RV_AMT_10) = Format_Money(str(task_rv_amt(10)))
         pData(COL_216.C_DIF_AMT_10) = Format_Money(str(task_dif_amt(10)))
         pData(COL_216.C_INV_AMT_11) = Format_Money(str(task_inv_amt(11)))
         pData(COL_216.C_RV_AMT_11) = Format_Money(str(task_rv_amt(11)))
         pData(COL_216.C_DIF_AMT_11) = Format_Money(str(task_dif_amt(11)))
         pData(COL_216.C_INV_AMT_12) = Format_Money(str(task_inv_amt(12)))
         pData(COL_216.C_RV_AMT_12) = Format_Money(str(task_rv_amt(12)))
         pData(COL_216.C_DIF_AMT_12) = Format_Money(str(task_dif_amt(12)))
         pData(COL_216.C_INV_AMT_01) = Format_Money(str(task_inv_amt(1)))
         pData(COL_216.C_RV_AMT_01) = Format_Money(str(task_rv_amt(1)))
         pData(COL_216.C_DIF_AMT_01) = Format_Money(str(task_dif_amt(1)))
         pData(COL_216.C_INV_AMT_02) = Format_Money(str(task_inv_amt(2)))
         pData(COL_216.C_RV_AMT_02) = Format_Money(str(task_rv_amt(2)))
         pData(COL_216.C_DIF_AMT_02) = Format_Money(str(task_dif_amt(2)))
         pData(COL_216.C_INV_AMT_03) = Format_Money(str(task_inv_amt(3)))
         pData(COL_216.C_RV_AMT_03) = Format_Money(str(task_rv_amt(3)))
         pData(COL_216.C_DIF_AMT_03) = Format_Money(str(task_dif_amt(3)))
         pData(COL_216.C_INV_AMT_04) = Format_Money(str(task_inv_amt(4)))
         pData(COL_216.C_RV_AMT_04) = Format_Money(str(task_rv_amt(4)))
         pData(COL_216.C_DIF_AMT_04) = Format_Money(str(task_dif_amt(4)))
         pData(COL_216.C_INV_AMT_05) = Format_Money(str(task_inv_amt(5)))
         pData(COL_216.C_RV_AMT_05) = Format_Money(str(task_rv_amt(5)))
         pData(COL_216.C_DIF_AMT_05) = Format_Money(str(task_dif_amt(5)))
         pData(COL_216.C_INV_AMT_06) = Format_Money(str(task_inv_amt(6)))
         pData(COL_216.C_RV_AMT_06) = Format_Money(str(task_rv_amt(6)))
         pData(COL_216.C_DIF_AMT_06) = Format_Money(str(task_dif_amt(6)))
         pData(COL_216.C_INV_AMT_07) = Format_Money(str(task_inv_amt(7)))
         pData(COL_216.C_RV_AMT_07) = Format_Money(str(task_rv_amt(7)))
         pData(COL_216.C_DIF_AMT_07) = Format_Money(str(task_dif_amt(7)))
         pData(COL_216.C_INV_AMT_08) = Format_Money(str(task_inv_amt(8)))
         pData(COL_216.C_RV_AMT_08) = Format_Money(str(task_rv_amt(8)))
         pData(COL_216.C_DIF_AMT_08) = Format_Money(str(task_dif_amt(8)))
         pData(COL_216.C_INV_AMT_09) = Format_Money(str(task_inv_amt(9)))
         pData(COL_216.C_RV_AMT_09) = Format_Money(str(task_rv_amt(9)))
         pData(COL_216.C_DIF_AMT_09) = Format_Money(str(task_dif_amt(9)))
         pData(COL_216.C_TOT_INV_AMT) = Format_Money(str(tot_task_inv_amt))
         pData(COL_216.C_TOT_RV_AMT) = Format_Money(str(tot_task_rv_amt))
         pData(COL_216.C_TOT_DIF_AMT) = Format_Money(str(tot_task_dif_amt))
         mArray.Add pData

   ' ผลรวมทั้งสิ้น
      pData(COL_216.C_ORG_CODE) = ""
      pData(COL_216.C_ORG_NAME) = "รวมทั้งสิ้น"
      pData(COL_216.C_INV_AMT_10) = Format_Money(str(tot_invoice(10)))
      pData(COL_216.C_RV_AMT_10) = Format_Money(str(tot_receive(10)))
      pData(COL_216.C_DIF_AMT_10) = Format_Money(str(tot_diffrence(10)))
      pData(COL_216.C_INV_AMT_11) = Format_Money(str(tot_invoice(11)))
      pData(COL_216.C_RV_AMT_11) = Format_Money(str(tot_receive(11)))
      pData(COL_216.C_DIF_AMT_11) = Format_Money(str(tot_diffrence(11)))
      pData(COL_216.C_INV_AMT_12) = Format_Money(str(tot_invoice(12)))
      pData(COL_216.C_RV_AMT_12) = Format_Money(str(tot_receive(12)))
      pData(COL_216.C_DIF_AMT_12) = Format_Money(str(tot_diffrence(12)))
      pData(COL_216.C_INV_AMT_01) = Format_Money(str(tot_invoice(1)))
      pData(COL_216.C_RV_AMT_01) = Format_Money(str(tot_receive(1)))
      pData(COL_216.C_DIF_AMT_01) = Format_Money(str(tot_diffrence(1)))
      pData(COL_216.C_INV_AMT_02) = Format_Money(str(tot_invoice(2)))
      pData(COL_216.C_RV_AMT_02) = Format_Money(str(tot_receive(2)))
      pData(COL_216.C_DIF_AMT_02) = Format_Money(str(tot_diffrence(2)))
      pData(COL_216.C_INV_AMT_03) = Format_Money(str(tot_invoice(3)))
      pData(COL_216.C_RV_AMT_03) = Format_Money(str(tot_receive(3)))
      pData(COL_216.C_DIF_AMT_03) = Format_Money(str(tot_diffrence(3)))
      pData(COL_216.C_INV_AMT_04) = Format_Money(str(tot_invoice(4)))
      pData(COL_216.C_RV_AMT_04) = Format_Money(str(tot_receive(4)))
      pData(COL_216.C_DIF_AMT_04) = Format_Money(str(tot_diffrence(4)))
      pData(COL_216.C_INV_AMT_05) = Format_Money(str(tot_invoice(5)))
      pData(COL_216.C_RV_AMT_05) = Format_Money(str(tot_receive(5)))
      pData(COL_216.C_DIF_AMT_05) = Format_Money(str(tot_diffrence(5)))
      pData(COL_216.C_INV_AMT_06) = Format_Money(str(tot_invoice(6)))
      pData(COL_216.C_RV_AMT_06) = Format_Money(str(tot_receive(6)))
      pData(COL_216.C_DIF_AMT_06) = Format_Money(str(tot_diffrence(6)))
      pData(COL_216.C_INV_AMT_07) = Format_Money(str(tot_invoice(7)))
      pData(COL_216.C_RV_AMT_07) = Format_Money(str(tot_receive(7)))
      pData(COL_216.C_DIF_AMT_07) = Format_Money(str(tot_diffrence(7)))
      pData(COL_216.C_INV_AMT_08) = Format_Money(str(tot_invoice(8)))
      pData(COL_216.C_RV_AMT_08) = Format_Money(str(tot_receive(8)))
      pData(COL_216.C_DIF_AMT_08) = Format_Money(str(tot_diffrence(8)))
      pData(COL_216.C_INV_AMT_09) = Format_Money(str(tot_invoice(9)))
      pData(COL_216.C_RV_AMT_09) = Format_Money(str(tot_receive(9)))
      pData(COL_216.C_DIF_AMT_09) = Format_Money(str(tot_diffrence(9)))
      pData(COL_216.C_TOT_INV_AMT) = Format_Money(str(invoice_amount))
      pData(COL_216.C_TOT_RV_AMT) = Format_Money(str(receive_amount))
      pData(COL_216.C_TOT_DIF_AMT) = Format_Money(str(diffrence_amount))
      mArray.Add pData
   
   A2_RepACCR216 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "A2_RepACCR216")
   err.Raise gErrhandler.LastErrNo, "A2_RepACCR216", gErrhandler.LastErrMsg
End Function

Private Sub cmdExp215_216_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  '#############  validate report  ################
   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If
   

    If Not ValidateFileName(txtTofile.Text) Then
       mLock.UnlockUI
       If txtTofile.Visible And txtTofile.Enabled Then
          txtTofile.SetFocus
       End If
       GoTo BEFORE_EXIT
    End If
    frmPreview.mSVSP.SaveFile = True
    frmPreview.mSVSP.FileName = Trim$(txtTofile.Text)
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
         If mCurrentReport = "ACCR215" Then strName = "รายงานค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ แยกตามรหัสงาน"
         If mCurrentReport = "ACCR216" Then strName = "รายงานสรุปรายได้ค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ"
         Call GetResMsg(0, GetMsg(Export_Complete, strName), "", _
                        vbInformation, MSG_TITLE_INFORMATION)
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdExp215_216_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Index = 13 Or Index = 14 Then
       If Not OnCmdOrgClick(mskOrg(Index), txtOrgName(Index), , ORG_POLL) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not OnCmdOrgClick(mskOrg(Index), txtOrgName(Index)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
BEFORE_EXIT:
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

Private Sub cmdPreview_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  '#############  validate report  ################
   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(txtTofile.Text) Then
         mLock.UnlockUI
         If txtTofile.Visible And txtTofile.Enabled Then
            txtTofile.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtTofile.Text)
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
'   If Not rpt.Previews(mErrCode) Then
'      If mErrCode <> RET_OK Then
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
    If rpt.Previews(mErrCode) Then
      If Not mCurrentReport = "ACCR215" And _
         Not mCurrentReport = "ACCR216" Then
         Call Openform_Child(frmPreview, frmMain.hwnd, True)
         
      ElseIf Not mErrCode = RET_DATA_NOT_FOUND Then
         Dim strName As String
         If mCurrentReport = "ACCR215" Then strName = "รายงานค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ แยกตามรหัสงาน"
         If mCurrentReport = "ACCR216" Then strName = "รายงานสรุปรายได้ค่าเช่าเครื่องจักรกล ประจำปีงบประมาณ"
         Call GetResMsg(0, GetMsg(Export_Complete, strName), "", _
                        vbInformation, MSG_TITLE_INFORMATION)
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPreview_Click")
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

   Debug.Print "cmdPrint_Click", treeReport.SelectedItem.Text
   If FlagSelectRpt = False Then
      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(txtTofile.Text) Then
         mLock.UnlockUI
         If txtTofile.Visible And txtTofile.Enabled Then
            txtTofile.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtTofile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   flagPrint = True
   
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

Private Sub cmdRent_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Dim frm As frmACCL003
   
   Set cls = New clsRenter
   Set frm = New frmACCL003
      
   Select Case Index
      Case 0, 1 'ACCR201
         If txtRenterCode(0).tag <> "" Or txtRenterCode(1).tag <> "" Then
            frm.LOCK_CBO = False
         Else
            frm.LOCK_CBO = True
         End If
         frm.RENTER_TYPE = GetRenterTypeCode(cboType(0).Text)
         Load frm
         frm.Show vbModal
         
         If Not frm.Cancel Then
               Select Case frm.RENTER_TYPE
                  Case RENTER_TYPE_CODE_A
                     cboType(0).listindex = 0
                  Case RENTER_TYPE_CODE_B
                     cboType(0).listindex = 1
                  Case RENTER_TYPE_CODE_C
                     cboType(0).listindex = 2
                  Case RENTER_TYPE_CODE_D
                     cboType(0).listindex = 3
               End Select
               txtRenterCode(Index).Text = frm.renter_code
               txtRenterCode(Index).tag = frm.renter_id
               txtRenterName(Index).Text = frm.RENTER_NAME
         End If
         
         Unload frm
         
      Case 2, 11 'ACCR202
          If txtRenterCode(2).tag <> "" Or txtRenterCode(11).tag <> "" Then
            frm.LOCK_CBO = False
         Else
            frm.LOCK_CBO = True
         End If
         frm.RENTER_TYPE = GetRenterTypeCode(cboType202.Text)
         Load frm
         frm.Show vbModal
         
         If Not frm.Cancel Then
               Select Case frm.RENTER_TYPE
                  Case RENTER_TYPE_CODE_A
                     cboType202.listindex = 0
                  Case RENTER_TYPE_CODE_B
                     cboType202.listindex = 1
                  Case RENTER_TYPE_CODE_C
                     cboType202.listindex = 2
                  Case RENTER_TYPE_CODE_D
                     cboType202.listindex = 3
               End Select
               txtRenterCode(Index).Text = frm.renter_code
               txtRenterCode(Index).tag = frm.renter_id
               txtRenterName(Index).Text = frm.RENTER_NAME
         End If
         
         Unload frm
'         If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboType202, cls) Then
'            GoTo BEFORE_EXIT
'         End If
                  
      Case 3, 4 'ACCR204, ACCR205
         If txtRenterCode(3).tag <> "" Or txtRenterCode(4).tag <> "" Then
            frm.LOCK_CBO = False
         Else
            frm.LOCK_CBO = True
         End If
         frm.RENTER_TYPE = GetRenterTypeCode(cboType(1).Text)
         Load frm
         frm.Show vbModal
         
         If Not frm.Cancel Then
               Select Case frm.RENTER_TYPE
                  Case RENTER_TYPE_CODE_A
                     cboType(1).listindex = 0
                  Case RENTER_TYPE_CODE_B
                     cboType(1).listindex = 1
                  Case RENTER_TYPE_CODE_C
                     cboType(1).listindex = 2
                  Case RENTER_TYPE_CODE_D
                     cboType(1).listindex = 3
               End Select
               txtRenterCode(Index).Text = frm.renter_code
               txtRenterCode(Index).tag = frm.renter_id
               txtRenterName(Index).Text = frm.RENTER_NAME
         End If
      
         Unload frm
         
      Case 5, 6 'ACCR206
         If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboType(2), cls) Then
            GoTo BEFORE_EXIT
         End If
         
      Case 7 'ACCR212
         If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboType(3), cls) Then
            GoTo BEFORE_EXIT
         End If
                  
      Case 8 'ACCR213
         If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboType(4), cls) Then
            GoTo BEFORE_EXIT
         End If
                  
      Case 9, 10 'ACCR215, ACCR216
         If txtRenterCode(9).tag <> "" Or txtRenterCode(10).tag <> "" Then
            frm.LOCK_CBO = False
         Else
            frm.LOCK_CBO = True
         End If
         frm.RENTER_TYPE = GetRenterTypeCode(cboType(5).Text)
         Load frm
         frm.Show vbModal
         
         If Not frm.Cancel Then
               Select Case frm.RENTER_TYPE
                  Case RENTER_TYPE_CODE_A
                     cboType(5).listindex = 0
                  Case RENTER_TYPE_CODE_B
                     cboType(5).listindex = 1
                  Case RENTER_TYPE_CODE_C
                     cboType(5).listindex = 2
                  Case RENTER_TYPE_CODE_D
                     cboType(5).listindex = 3
               End Select
               txtRenterCode(Index).Text = frm.renter_code
               txtRenterCode(Index).tag = frm.renter_id
               txtRenterName(Index).Text = frm.RENTER_NAME
         End If
      
         Unload frm
   End Select

BEFORE_EXIT:
   Set cls = Nothing
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRent_Click")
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

   If Not SelectFileDialog(cmdDialog, txtTofile) Then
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

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle
   
   mskOrg(Index).tag = ""
   txtOrgName(Index).Text = ""
   
   If Index = 7 Or Index = 8 Then
      cboDebtor.Clear
   End If
   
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

   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Index = 13 Or Index = 14 Then
       If Not GetOrg_Acc(cls, mskOrg(Index), ORG_POLL) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not GetOrg_Acc(cls, mskOrg(Index)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   mskOrg(Index).Text = cls.org_fullcode
   mskOrg(Index).tag = cls.ORG_ID
   txtOrgName(Index).Text = cls.org_name
   
   If Index = 7 Or Index = 8 Then
      If mskOrg(7).Text = gConstOrgFormat Or mskOrg(8).Text = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      If optPaySeq.value Then
         Call LoadCboDebtor(cboDebtor, "I", mCArray_cbo, Unformat_Org(mskOrg(7).Text), Unformat_Org(mskOrg(8).Text), , False)
      Else
         Call LoadCboDebtor(cboDebtor, "P", mCArray_cbo, Unformat_Org(mskOrg(7).Text), Unformat_Org(mskOrg(8).Text), , False)
      End If
   End If
   
BEFORE_EXIT:
   Set cls = Nothing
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

Private Sub optPayAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim eERR As Enum_ErrorType

   If Not AccValidate_Org_FromTo_Ex(mskOrg(7), txtOrgName(7), mskOrg(8), txtOrgName(8), "ลูกหนี้ของหน่วยงาน", "ลูกหนี้ของหน่วยงาน (ถึง)", True, False, eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskOrg(7).Visible And mskOrg(7).Enabled Then
            mskOrg(7).SetFocus
         End If
      Else
         If mskOrg(8).Visible And mskOrg(8).Enabled Then
            mskOrg(8).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If

   If optPayAll.value Then
      cboDebtor.Clear
      Call LoadCboDebtor(cboDebtor, "P", mCArray_cbo, Unformat_Org(mskOrg(7).Text), Unformat_Org(mskOrg(8).Text), , False)
      txtPaySeqNoFrom.Text = ""
      txtPaySeqNoTo.Text = ""
      txtPaySeqNoFrom.Locked = True
      txtPaySeqNoTo.Locked = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPayAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optPaySeq_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim eERR As Enum_ErrorType

   If Not AccValidate_Org_FromTo_Ex(mskOrg(7), txtOrgName(7), mskOrg(8), txtOrgName(8), "ลูกหนี้ของหน่วยงาน", "ลูกหนี้ของหน่วยงาน (ถึง)", True, False, eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskOrg(7).Visible And mskOrg(7).Enabled Then
            mskOrg(7).SetFocus
         End If
      Else
         If mskOrg(8).Visible And mskOrg(8).Enabled Then
            mskOrg(8).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optPaySeq.value Then
      cboDebtor.Clear
      Call LoadCboDebtor(cboDebtor, "I", mCArray_cbo, Unformat_Org(mskOrg(7).Text), Unformat_Org(mskOrg(8).Text), , False)
      txtPaySeqNoFrom.Locked = False
      txtPaySeqNoTo.Locked = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optPaySeq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub treeReport_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim Key As String
   
   Key = treeReport.SelectedItem.Key
   mCurrentReport = treeReport.SelectedItem.Key
   
   For i = 0 To FrameCondition.count - 1
      FrameCondition(i).Visible = False
   Next i
   
   If Not Key = "ACCS247" Then
      cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
      cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
      chkToFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
      chkToFile.value = vbUnchecked
      txtTofile.Locked = True
      txtTofile.Text = ""
      cmdToFile.Enabled = False
      cmdExp215_216.Visible = False
   End If
   
'   cmdPrint.Visible = True
'   cmdPrint.Enabled = True
'   cmdPreview.Visible = True
'   cmdPreview.Enabled = True
'   cmdExp215_216.Visible = False
'   cmdExp215_216.Enabled = False
'   chkToFile.Enabled = True
'   chkToFile.value = Unchecked
'   txtTofile.Locked = True
'   cmdToFile.Enabled = False

   Select Case treeReport.SelectedItem.Key
   
      Case "ACCR201"
         FrameCondition(0).Visible = True
         txtYear201.Text = gUser.Default_Budget_Year
         cboMonth(0).listindex = -1
         cboMonth(1).listindex = -1
         txtYearFrom201.Text = ""
         txtYearTo201.Text = ""
         cboType(0).listindex = 4
         txtRenterCode(0).Text = ""
         txtRenterCode(1).Text = ""
         mskOrg(15).Text = Format_Org(gUser.org_fullcode)
         mskOrg(15).tag = gUser.ORG_ID
         txtOrgName(15).Text = gUser.org_name
         mskOrg(16).Text = gConstOrgFormat
         mskOrg(16).tag = ""
         txtOrgName(16).Text = ""
         txtRecBgYear(0).Text = ""
         
         If txtYear201.Visible And txtYear201.Enabled Then
            txtYear201.SetFocus
         End If
         
         FlagSelectRpt = True
         
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
        cmdPrint.Visible = True
        cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdPreview.Visible = True
        cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdExp215_216.Visible = False
        cmdExp215_216.Enabled = False
      
      Case "ACCR202"
         FrameCondition(1).Visible = True
         txtYear202.Text = gUser.Default_Budget_Year
         mskOrg(21).Text = Format_Org(gUser.org_fullcode)
         txtOrgName(21).Text = gUser.org_name
         mskOrg(22).Text = gConstOrgFormat
         txtOrgName(22).Text = ""
         cboType202.listindex = 4
         txtRenterCode(2).Text = ""
         txtRenterCode(11).Text = ""
         mskDate(0).Text = gConstMskDate
         mskDate(1).Text = gConstMskDate
         mskDate(12).Text = gConstMskDate
         mskDate(13).Text = gConstMskDate
         cboOrgTask(2).listindex = 0
         cboMonth(9).listindex = -1
         cboMonth(10).listindex = -1
         txtRentYear(6).Text = ""
         txtRentYear(7).Text = ""
         txtRecBgYear(1).Text = ""
         
         If txtYear202.Visible And txtYear202.Enabled Then
            txtYear202.SetFocus
         End If
                 
         FlagSelectRpt = True
                  
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
        cmdPrint.Visible = True
        cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdPreview.Visible = True
        cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdExp215_216.Visible = False
        cmdExp215_216.Enabled = False
      
      Case "ACCR203"
         FrameCondition(2).Visible = True
         txtYear203(0).Text = gUser.Default_Budget_Year
         mskOrg(0).Text = Format_Org(gUser.org_fullcode)
         mskOrg(0).tag = gUser.ORG_ID
         txtOrgName(0).Text = gUser.org_name
         cboMonth(2).listindex = -1
         txtYear203(1).Text = ""
         txtJrBgYear(0).Text = ""
         
         If txtYear203(0).Visible And txtYear203(0).Enabled Then
            txtYear203(0).SetFocus
         End If
         
         FlagSelectRpt = True
         
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
        cmdPrint.Visible = True
        cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdPreview.Visible = True
        cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdExp215_216.Visible = False
        cmdExp215_216.Enabled = False
      
      Case "ACCR204", "ACCR205"
         FrameCondition(3).Visible = True
         
           If treeReport.SelectedItem.Key = "ACCR204" Then
            lblDate.Caption = "วันที่ได้รับค่าเช่า จากส่วนวิชาการ "
            lblJrBgYear.Visible = False
            txtJrBgYear(1).Visible = False
            txtJrBgYear(1).Enabled = False
'            chkSummary.Visible = True
'            chkSummary.value = 0
            chkSummary.Visible = False
         Else
            lblDate.Caption = "วันที่"
            lblJrBgYear.Visible = True
            txtJrBgYear(1).Visible = True
            txtJrBgYear(1).Enabled = True
            chkSummary.Visible = False
         End If
         
         txtYear205.Text = gUser.Default_Budget_Year
         
         mskOrg(17).Text = Format_Org(gUser.org_fullcode)
         mskOrg(17).tag = gUser.ORG_ID
         txtOrgName(17).Text = gUser.org_name
         mskOrg(18).Text = gConstOrgFormat
         mskOrg(18).tag = ""
         txtOrgName(18).Text = ""
         
         cboType(1).listindex = 4
         cboOrgTask(0).listindex = 0
         txtRenterCode(3).Text = ""
         txtRenterCode(4).Text = ""
               
         mskDate(2).Text = gConstMskDate
         mskDate(3).Text = gConstMskDate
         
         If txtYear205.Visible And txtYear205.Enabled Then
            txtYear205.SetFocus
         End If
         
         cboMonth(3).listindex = 0
         cboMonth(4).listindex = 0
         txtRentYear(0).Text = ""
         txtRentYear(1).Text = ""
         
         FlagSelectRpt = True
         
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
        cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdPreview.Visible = True
        cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdExp215_216.Visible = False
        cmdExp215_216.Enabled = False
      
      Case "ACCR206"
         FrameCondition(4).Visible = True
         txtYear206.Text = gUser.Default_Budget_Year
         cboType(2).listindex = 0
         txtRenterCode(5).Text = ""
         txtRenterCode(6).Text = ""
         cboMonth(5).listindex = 0
         cboMonth(6).listindex = 0
         txtRentYear(2).Text = ""
         txtRentYear(3).Text = ""
         cboOrgTask(1).listindex = 0
         
         If txtYear206.Visible And txtYear206.Enabled Then
            txtYear206.SetFocus
         End If
         
         FlagSelectRpt = True
         
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
        cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdPreview.Visible = True
        cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        cmdExp215_216.Visible = False
        cmdExp215_216.Enabled = False
      
      Case "ACCR207", "ACCR208", "ACCR218", "ACCR220", "ACCR221"
         FrameCondition(5).Visible = True
         txtYear207.Text = gUser.Default_Budget_Year
         mskOrg(1).Text = Format_Org(gUser.org_fullcode)
         mskOrg(1).tag = gUser.ORG_ID
         txtOrgName(1).Text = gUser.org_name
         mskOrg(2).Text = gConstOrgFormat
         mskOrg(2).tag = ""
         txtOrgName(2).Text = ""
         txtRecBgYear(2).Text = ""
         mskDate(5).Text = gConstMskDate
         mskDate(6).Text = gConstMskDate
            
         If txtYear207.Visible And txtYear207.Enabled Then
            txtYear207.SetFocus
         End If
         
         If treeReport.SelectedItem.Key = "ACCR220" Then
            lblBgYearType.Visible = True
            cboBgYearType.Visible = True
            Label18.Caption = "ปีงบประมาณ"
            Label97.Caption = "ปีงบประมาณที่ได้รับเงินคืน"
            Label16.Visible = False
            mskDate(5).Visible = False
            mskDate(5).Enabled = False
            cmdDate(5).Visible = False
            cmdDate(5).Enabled = False
            Label15.Visible = False
            mskDate(6).Visible = False
            mskDate(6).Enabled = False
            cmdDate(6).Visible = False
            cmdDate(6).Enabled = False
            Label80.Visible = False
            cboDateType.Visible = False
            
            lblRepatriateType.Top = 1830
            cboRepatriateType.Top = 1770
            lblDocStatus.Top = 2220
            cboDocStatus.Top = 2160
            lblType.Top = 2580
            cboRevenueType.Top = 2520
            
            lblRepatriateType.Visible = True
            lblDocStatus.Visible = True
            lblType.Visible = True
            cboRepatriateType.Visible = True
            cboRepatriateType.Enabled = True
            cboDocStatus.Visible = True
            cboDocStatus.Enabled = True
            cboRevenueType.Visible = True
            cboRevenueType.Enabled = True
            
            If txtYear207.Visible And txtYear207.Enabled Then
               txtYear207.SetFocus
            End If
            
'            Label97.Visible = False
'            txtRecBgYear(2).Visible = False
'            txtRecBgYear(2).Enabled = False
         Else
            lblBgYearType.Visible = False
            cboBgYearType.Visible = False
            Label18.Caption = "ปีงบประมาณที่ได้รับเงิน"
            Label97.Caption = "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
            Label16.Visible = True
            mskDate(5).Visible = True
            mskDate(5).Enabled = True
            cmdDate(5).Visible = True
            cmdDate(5).Enabled = True
            Label15.Visible = True
            mskDate(6).Visible = True
            mskDate(6).Enabled = True
            cmdDate(6).Visible = True
            cmdDate(6).Enabled = True
            Label80.Visible = True
            cboDateType.Visible = True
            Label80.Top = 2220
            cboDateType.Top = 2160

            lblRepatriateType.Visible = False
            lblDocStatus.Visible = False
            lblType.Visible = False
            cboRepatriateType.Visible = False
            cboRepatriateType.Enabled = False
            cboDocStatus.Visible = False
            cboDocStatus.Enabled = False
            cboRevenueType.Visible = False
            cboRevenueType.Enabled = False
'            Label97.Visible = True
'            txtRecBgYear(2).Visible = True
'            txtRecBgYear(2).Enabled = True
         End If
         
         FlagSelectRpt = True
         
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
      
      Case "ACCR209"
         FrameCondition(6).Visible = True
         txtYear209.Text = gUser.Default_Budget_Year
         cboPeriod.listindex = 2
         mskOrg(3).Text = Format_Org(gUser.org_fullcode)
         mskOrg(3).tag = gUser.ORG_ID
         txtOrgName(3).Text = gUser.org_name
         mskOrg(4).Text = gConstOrgFormat
         mskOrg(4).tag = ""
         txtOrgName(4).Text = ""
         txtRecBgYear(3).Text = ""
         
         FlagSelectRpt = True
         
         If txtYear209.Visible And txtYear209.Enabled Then
            txtYear209.SetFocus
         End If
         
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
      
      Case "ACCR210"
         FrameCondition(7).Visible = True
         txtYear210.Text = gUser.Default_Budget_Year
         mskOrg(7).Text = Format_Org(gUser.org_fullcode)
         mskOrg(7).tag = gUser.ORG_ID
         txtOrgName(7).Text = gUser.org_name
         mskOrg(8).Text = gConstOrgFormat
         mskOrg(8).tag = ""
         txtOrgName(8).Text = ""
         optPaySeq = True
         txtPaySeqNoFrom.Text = ""
         txtPaySeqNoTo.Text = ""
         txtRecBgYear(4).Text = ""
         
         Set mCArray_cbo = New CgrdArray
         Call mCArray_cbo.Init(COL_DEBTOR.C_COUNT)
         
         cboDebtor.Clear
         Call LoadCboDebtor(cboDebtor, "I", mCArray_cbo, gUser.org_fullcode, , , False)
         
         FlagSelectRpt = True
         
         If txtYear210.Visible And txtYear210.Enabled Then
            txtYear210.SetFocus
         End If
      
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
         
      Case "ACCR211", "ACCR217"
         FrameCondition(8).Visible = True
         txtYear211.Text = gUser.Default_Budget_Year
         mskDate(4).Text = gConstMskDate
         mskDate(7).Text = gConstMskDate
         mskOrg(5).Text = Format_Org(gUser.org_fullcode)
         mskOrg(5).tag = gUser.ORG_ID
         txtOrgName(5).Text = gUser.org_name
         mskOrg(6).Text = gConstOrgFormat
         txtRecBgYear(5).Text = ""
         FlagSelectRpt = True
         
         If treeReport.SelectedItem.Key = "ACCR211" Then
            Label32.Caption = "ปีงบประมาณที่รับเงิน"
         Else
             Label32.Caption = "รายรับของปีงบประมาณ"
         End If
         
         If txtYear211.Visible And txtYear211.Enabled Then
            txtYear211.SetFocus
         End If
                 
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
         
      Case "ACCR212"
         FrameCondition(9).Visible = True
         txtYear212.Text = gUser.Default_Budget_Year
         mskOrg(9).Text = Format_Org(gUser.org_fullcode)
         mskOrg(9).tag = gUser.ORG_ID
         txtOrgName(9).Text = gUser.org_name
         mskOrg(10).Text = gConstOrgFormat
         mskOrg(10).tag = ""
         txtOrgName(10).Text = ""
         cboType(3).listindex = 4
         txtRenterCode(7).Text = ""
         
         FlagSelectRpt = True
         
         If txtYear212.Visible And txtYear212.Enabled Then
            txtYear212.SetFocus
         End If
      
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
      
      Case "ACCR213"
         FrameCondition(10).Visible = True
         txtYear213.Text = gUser.Default_Budget_Year
         mskOrg(11).Text = Format_Org(gUser.org_fullcode)
         mskOrg(11).tag = gUser.ORG_ID
         txtOrgName(11).Text = gUser.org_name
         cboType(4).listindex = 4
         txtRenterCode(8).Text = ""
         txtRenterCode(8).tag = ""
         txtRenterName(8).Text = ""
         mskDate(8).Text = gConstMskDate
         mskDate(9).Text = gConstMskDate
         
         FlagSelectRpt = True
         
         If txtYear213.Visible And txtYear213.Enabled Then
            txtYear213.SetFocus
         End If
         
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
         
         Case "ACCR214"
               FrameCondition(11).Visible = True
               txtBgYear214.Text = gUser.Default_Budget_Year
               mskOrg(12).Text = Format_Org(gUser.org_fullcode)
               mskOrg(12).tag = gUser.ORG_ID
               mskOrg(25).Text = gConstOrgFormat
               txtOrgName(12).Text = gUser.org_name
               txtBailDocNo.Text = ""
               cboBailStatus.listindex = 2
               mskDate(18).Text = gConstMskDate
               mskDate(19).Text = gConstMskDate
                        
               FlagSelectRpt = True
               
               If txtBgYear214.Visible And txtBgYear214.Enabled Then
                  txtBgYear214.SetFocus
               End If
               
               lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
               cmdPrint.Visible = True
               cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
               cmdPreview.Visible = True
               cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
               cmdExp215_216.Visible = False
               cmdExp215_216.Enabled = False
         
         Case "ACCR215", "ACCR216"
               FrameCondition(12).Visible = True
               txtYear215.Text = gUser.Default_Budget_Year
               mskOrg(13).Text = gConstOrgFormat
               mskOrg(13).tag = ""
               txtOrgName(13).Text = ""
               mskOrg(14).Text = gConstOrgFormat
               mskOrg(14).tag = ""
               txtOrgName(14).Text = ""
               mskDate(10).Text = gConstMskDate
               mskDate(11).Text = gConstMskDate
               mskDate(16).Text = gConstMskDate
               mskDate(17).Text = gConstMskDate
                        
               FlagSelectRpt = True
               
               If txtYear215.Visible And txtYear215.Enabled Then
                  txtYear215.SetFocus
               End If
               
               cboMonth(7).listindex = 0
               cboMonth(8).listindex = 0
               txtRentYear(4).Text = ""
               txtRentYear(5).Text = ""
               cboType(5).listindex = 4
               txtRenterCode(9).Text = ""
               txtRenterCode(10).Text = ""
               txtRenterName(9).Text = ""
               txtRenterName(10).Text = ""
               
               lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
               cmdPrint.Visible = False
               cmdPrint.Enabled = False
               cmdPreview.Visible = False
               cmdPreview.Enabled = False
               cmdExp215_216.Visible = True
               cmdExp215_216.Enabled = cBoolTag(treeReport.SelectedItem.tag)
                              
'               If mCurrentReport = "ACCR215" Then
'                  cboRentMMType.Clear
'                  cboRentMMType.AddItem ""
'                  cboRentMMType.AddItem "ค่าเช่าประจำเดือนตามการใช้งาน"
'                  cboRentMMType.AddItem "ค่าเช่าประจำเดือนตามวันที่หนังสือ"
'                  cboRentMMType.listindex = 0
'                  labRentMonthType.ForeColor = &H80000012
'               Else
                  cboRentMMType.Clear
                  cboRentMMType.AddItem "ค่าเช่าประจำเดือนตามการใช้งาน"
                  cboRentMMType.AddItem "ค่าเช่าประจำเดือนตามวันที่หนังสือ"
                  cboRentMMType.listindex = 0
                  labRentMonthType.ForeColor = &HFF0000
'               End If
               
        Case "ACCR219"
            FrameCondition(13).Visible = True
            txtYear219.Text = gUser.Default_Budget_Year
            mskOrg(23).Text = Format_Org(gUser.org_fullcode)
            mskOrg(23).tag = gUser.ORG_ID
            txtOrgName(23).Text = gUser.org_name
            mskOrg(24).Text = gConstOrgFormat
            mskOrg(24).tag = ""
            txtOrgName(24).Text = ""
            mskDate(14).Text = gConstMskDate
            mskDate(15).Text = gConstMskDate
            
            cboCreditorName.Clear
            Call LoadCboSelectCreditorName(cboCreditorName, mCreditor, , False)
            
            If txtYear219.Visible And txtYear219.Enabled Then
               txtYear219.SetFocus
            End If
            
            FlagSelectRpt = True
            
            lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
            cmdPrint.Visible = True
            cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
            cmdPreview.Visible = True
            cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
            cmdExp215_216.Visible = False
            cmdExp215_216.Enabled = False
         
      Case "ACCR222"
         FrameCondition(14).Visible = True
         txtYear222.Text = gUser.Default_Budget_Year
         mskDate(20).Text = gConstMskDate
         mskOrg(26).Text = Format_Org(gUser.org_fullcode)
         mskOrg(26).tag = gUser.ORG_ID
         txtOrgName(26).Text = gUser.org_name
         mskOrg(27).Text = gConstOrgFormat
         mskOrg(27).tag = ""
         txtOrgName(27).Text = ""
         cboDataGroup.listindex = 0
         
         FlagSelectRpt = True
         
         If txtYear222.Visible And txtYear222.Enabled Then
            txtYear222.SetFocus
         End If
      
         lblReport.Caption = treeReport.SelectedItem + " (" + treeReport.SelectedItem.Key + ")"
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
      
      Case Else
         lblReport.Caption = ""
         FlagSelectRpt = False
         cmdPrint.Visible = True
         cmdPrint.Enabled = False
         cmdPreview.Enabled = False
         cmdPreview.Visible = True
         cmdExp215_216.Visible = False
         cmdExp215_216.Enabled = False
         chkToFile.Enabled = False
         txtTofile.Locked = True
         cmdToFile.Enabled = False
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_Click")
   err.Raise gErrhandler.LastErrNo, "treeReport_Click", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Integer
   
   For i = 0 To cboMonth.count - 1
      If i = 2 Then
         Call LoadComboBudgetMonth(cboMonth(i), , False)
      ElseIf i = 0 Or i = 1 Or i = 3 Or i = 4 Or i = 5 Or i = 6 Or i = 7 Or i = 8 Or i = 9 Or i = 10 Then
         cboMonth(i).Clear
         Call LoadComboMonth(cboMonth(i))
         Call cboMonth(i).AddItem("", 0)
      Else
         Call LoadComboBudgetMonth(cboMonth(i), , True)
      End If
   Next i
   
   For i = 0 To cboType.count - 1
      cboType(i).Clear
      cboType(i).AddItem RENTER_TYPE_DESC_A
      cboType(i).AddItem RENTER_TYPE_DESC_B
      cboType(i).AddItem RENTER_TYPE_DESC_C
      cboType(i).AddItem RENTER_TYPE_DESC_D
'      If i <> 2 Then
         cboType(i).AddItem "ทั้งหมด"
         cboType(i).listindex = 4
'      Else
'         cboType(i).listindex = 0
'      End If
   Next i
   
   cboType202.Clear
   cboType202.AddItem RENTER_TYPE_DESC_A
   cboType202.AddItem RENTER_TYPE_DESC_B
   cboType202.AddItem RENTER_TYPE_DESC_C
   cboType202.AddItem RENTER_TYPE_DESC_D
   cboType202.AddItem "ทั้งหมด"
   cboType202.listindex = 4
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboOrderBy.Clear
   cboOrderBy.AddItem "วันที่ใบเสร็จ"
   cboOrderBy.AddItem "เลขที่ใบเสร็จ"
   cboOrderBy.listindex = 0
   
   cboPeriod.Clear
   cboPeriod.AddItem "1"
   cboPeriod.AddItem "2"
   cboPeriod.AddItem "ทั้งหมด"
   
   cboBailType.AddItem "หลักประกันสู้ราคาขายทอดตลาด เครื่องจักร"
   cboBailType.AddItem "หลักประกันสู้ราคาขายทอดตลาด พัสดุชำรุด"
   cboBailType.AddItem "หลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำนักงาน"
   cboBailType.AddItem "หลักประกันสู้ราคาขายทอดตลาด อาคาร / สำนักงาน"
   cboBailType.AddItem "หลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ"
   cboBailType.listindex = 0
   
   cboBailStatus.AddItem "คืนเงินแล้ว"
   cboBailStatus.AddItem "ยังไม่คืนเงิน"
   cboBailStatus.AddItem "ทั้งหมด"
   cboBailStatus.listindex = 2
   
   cboFormat.Clear
   cboFormat.AddItem "รูปแบบเก่า"
   cboFormat.AddItem "รูปแบบใหม่"
   cboFormat.listindex = 0
   
   For i = 0 To cboOrgTask.count - 1
      cboOrgTask(i).Clear
      cboOrgTask(i).AddItem "ทั้งหมด"
      cboOrgTask(i).AddItem "งานบำรุง"
      cboOrgTask(i).AddItem "งานก่อสร้าง"
      cboOrgTask(i).listindex = 0
   Next i
   
   '**** R219 *****'
   cboBailType219.Clear
   cboBailType219.AddItem "ทั้งหมด"
   cboBailType219.AddItem "หลักประกันสู้ราคาขายทอดตลาด เครื่องจักร"
   cboBailType219.AddItem "หลักประกันสู้ราคาขายทอดตลาด พัสดุชำรุด"
   cboBailType219.AddItem "หลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำนักงาน"
   cboBailType219.AddItem "หลักประกันสู้ราคาขายทอดตลาด อาคาร / สำนักงาน"
   cboBailType219.AddItem "หลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ"
   cboBailType219.AddItem "เงินประกันสัญญาอื่นๆ"
   cboBailType219.listindex = 0
   
   cboStatus219.Clear
   cboStatus219.AddItem "ทั้งหมด"
   cboStatus219.AddItem "ยังไม่คืนเงินประกัน"
   cboStatus219.AddItem "คืนเงินประกันแล้ว"
   cboStatus219.AddItem "ยึดเงินประกันแล้ว"
   cboStatus219.listindex = 0
   
   cboRepatriateType.Clear
   cboRepatriateType.AddItem "ส่งคืนเข้าบัญชีหน่วยงาน"
   cboRepatriateType.AddItem "ส่งคืนเข้ารายได้แผ่นดิน"
   cboRepatriateType.AddItem "ส่งคืนเจ้าหนี้เงินประกันสัญญา"
   cboRepatriateType.AddItem "ทั้งหมด"
   cboRepatriateType.listindex = 3
   
   cboDocStatus.Clear
   cboDocStatus.AddItem "อยู่ระหว่างดำเนินการเบิกจ่าย"
   cboDocStatus.AddItem "จ่ายคืนหน่วยงาน/คลังแล้ว"
   cboDocStatus.AddItem "ไม่อนุมัติให้ถอนคืน"
   cboDocStatus.AddItem "ทั้งหมด"
   cboDocStatus.listindex = 3
     
   cmdPrint.Enabled = False
   cmdPreview.Enabled = False
   chkToFile.Enabled = False
   txtTofile.Locked = True
   cmdToFile.Enabled = False
   
   cboRevenueType.Clear
   cboRevenueType.AddItem "ทั้งหมด"
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A20
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A21
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A41
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A22
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A23
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A38
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A43
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A39
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A24
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A25
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A33
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A26
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A27
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A28
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A36
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A42
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A37
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A29
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A30
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A34
   cboRevenueType.AddItem REVENUE_TYPE_DESC_A35
   cboRevenueType.listindex = 0
 
   ReDim mRevenueTypeId(0 To cboRevenueType.ListCount - 1) As String
   
   For i = 0 To cboRevenueType.ListCount - 1
      mRevenueTypeId(i) = i
   Next i

   cboDateType.Clear
   cboDateType.AddItem "วันที่ใบเสร็จรับเงิน"
   cboDateType.AddItem "วันที่เงินเข้าคลัง"
   cboDateType.listindex = 0
    
   cboDataGroup.Clear
   cboDataGroup.AddItem "ทั้งหมด"
   cboDataGroup.AddItem "ลูกหนี้คงค้าง"
   cboDataGroup.AddItem "เจ้าหนี้ค้างจ่าย"
   cboDataGroup.listindex = 0
   
'   ประเภทปีงบประมาณ
   cboBgYearType.Clear
   cboBgYearType.AddItem "ปีงบประมาณที่ขอถอนคืน"
   cboBgYearType.AddItem "ปีงบประมาณต้นเรื่อง"
   cboBgYearType.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData_Preview() As Boolean
On Error GoTo ErrHandle

   Dim cls As clsRenter
   Set cls = New clsRenter
   Dim eERR As Enum_ErrorType
   Dim strMyFr As String
   Dim strMyTo As String
   Dim mm As String
   
   ValidateData_Preview = False
   
   Select Case mCurrentReport
      Case "ACCR201"
         If Not AccValidate_BudgetYear(txtYear201.Text, lblYear(0).Caption, True) Then
            mLock.UnlockUI
            If txtYear201.Visible And txtYear201.Enabled Then
               txtYear201.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
          If Not AccValidate_BudgetYear(txtRecBgYear(0).Text, lblRecBgYear(0).Caption, False) Then
            mLock.UnlockUI
            If txtRecBgYear(0).Visible And txtRecBgYear(0).Enabled Then
               txtRecBgYear(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
           '====== เงื่อนไข ค่าเช่าประจำปี / เดือน
         mm = ""
         strMyFr = ""
         strMyTo = ""
         If cboMonth(0).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(0), mm)
            mm = Format$(val(mm), "00")
            If txtYearFrom201.Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtYearFrom201.Visible And txtYearFrom201.Enabled Then
                     txtYearFrom201.SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyFr = Trim(txtYearFrom201.Text) & mm
         End If
      
         If cboMonth(1).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(1), mm)
            mm = Format$(val(mm), "00")
            If txtYearTo201.Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtYearTo201.Visible And txtYearTo201.Enabled Then
                     txtYearTo201.SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyTo = Trim(txtYearTo201.Text) & mm
         Else
            If cboMonth(0).Text <> "" Then
               cboMonth(1).Text = cboMonth(0).Text
               txtYearTo201.Text = txtYearFrom201.Text
            End If
            strMyTo = strMyFr
         End If
      
         If val(strMyFr) > val(strMyTo) Then
               MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboMonth(0).Visible And cboMonth(0).Enabled Then
                  cboMonth(0).SetFocus
               End If
               GoTo BEFORE_EXIT
         End If
                  
       If Not AccValidate_Renter_FromTo_ex(cboType(0), txtRenterCode(0), txtRenterCode(1), txtRenterName(0), txtRenterName(1), "ผู้เช่า จาก", "ผู้เช่า ถึง", cls, eERR, False, False) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtRenterCode(0).Visible And txtRenterCode(0).Enabled Then
                  txtRenterCode(0).SetFocus
               End If
            Else
               If txtRenterCode(1).Visible And txtRenterCode(1).Enabled Then
                  txtRenterCode(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
      
       If mskOrg(15).Text <> gConstOrgFormat And mskOrg(16).Text = gConstOrgFormat Then mskOrg(16).Text = mskOrg(15).Text
       
        If Not AccValidate_Org_FromTo_Ex(mskOrg(15), txtOrgName(15), mskOrg(16), txtOrgName(16), "ศูนย์ฯ ผู้ให้เช่า", "ศูนย์ฯ ผู้ให้เช่า (ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(15).Visible And mskOrg(15).Enabled Then
                  mskOrg(15).SetFocus
               End If
            Else
               If mskOrg(16).Visible And mskOrg(16).Enabled Then
                  mskOrg(16).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
'=============================================================================================
      Case "ACCR202"
         If Not AccValidate_BudgetYear(txtYear202.Text, lblYear(1).Caption, True) Then
            mLock.UnlockUI
            If txtYear202.Visible And txtYear202.Enabled Then
               txtYear202.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

            '==== ศูนย์ฯ ผู้ให้เช่า
         If mskOrg(21).Text <> gConstOrgFormat And mskOrg(22).Text = gConstOrgFormat Then mskOrg(22).Text = mskOrg(21).Text
         If txtOrgName(21).Text <> "" And txtOrgName(22).Text = "" Then txtOrgName(22).Text = txtOrgName(21).Text
            
         If Not AccValidate_Org_FromTo_Ex(mskOrg(21), txtOrgName(21), mskOrg(22), txtOrgName(22), "ศูนย์ฯ ผู้ให้เช่า", "ศูนย์ฯ ผู้ให้เช่า (ถึง)", True, False, eERR) Then
                 mLock.UnlockUI
                 If eERR = ERR_TYPE_FROM Then
                    If mskOrg(21).Visible And mskOrg(21).Enabled Then
                       mskOrg(21).SetFocus
                    End If
                 Else
                    If mskOrg(22).Visible And mskOrg(22).Enabled Then
                       mskOrg(22).SetFocus
                    End If
                 End If
                 GoTo BEFORE_EXIT
         End If
         
           '====== เงื่อนไข ค่าเช่าประจำปี / เดือน
         mm = ""
         strMyFr = ""
         strMyTo = ""
         If cboMonth(9).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(9), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(6).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(6).Visible And txtRentYear(6).Enabled Then
                     txtRentYear(6).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyFr = Trim(txtRentYear(6).Text) & mm
         End If
      
         If cboMonth(10).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(10), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(7).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(7).Visible And txtRentYear(7).Enabled Then
                     txtRentYear(7).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyTo = Trim(txtRentYear(7).Text) & mm
         Else
            If cboMonth(9).Text <> "" Then
               cboMonth(10).Text = cboMonth(9).Text
               txtRentYear(7).Text = txtRentYear(6).Text
            End If
            strMyTo = strMyFr
         End If
      
         If val(strMyFr) > val(strMyTo) Then
               MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboMonth(9).Visible And cboMonth(9).Enabled Then
                  cboMonth(9).SetFocus
               End If
               GoTo BEFORE_EXIT
         End If
         
           '==== ผู้เช่า
         If Not AccValidate_Renter_FromTo_ex(cboType202, txtRenterCode(2), txtRenterCode(11), txtRenterName(2), txtRenterName(11), "ผู้เช่า", "ผู้เช่า (ถึง)", , eERR, False, False) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtRenterCode(2).Visible And txtRenterCode(2).Enabled Then
                  txtRenterCode(2).SetFocus
               End If
            Else
               If txtRenterCode(11).Visible And txtRenterCode(11).Enabled Then
                  txtRenterCode(11).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
       
         '===== วันที่แจ้งหนี้
         If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่แจ้งหนี้", "วันที่แจ้งหนี้ (ถึง)", False, False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(0).Visible And mskDate(0).Enabled Then
                  mskDate(0).SetFocus
               End If
            Else
               If mskDate(1).Visible And mskDate(1).Enabled Then
                  mskDate(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
              '===== วันที่หนังสือ
         If Not AccValidate_Date_FromTo_Ex(mskDate(12), mskDate(13), "วันที่หนังสือ", "วันที่หนังสือ(ถึง)", False, False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(12).Visible And mskDate(12).Enabled Then
                  mskDate(12).SetFocus
               End If
            Else
               If mskDate(13).Visible And mskDate(13).Enabled Then
                  mskDate(13).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtRecBgYear(1).Text, lblRecBgYear(1).Caption, False) Then
            mLock.UnlockUI
            If txtRecBgYear(1).Visible And txtRecBgYear(1).Enabled Then
               txtRecBgYear(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
'=============================================================================================
      Case "ACCR203"
         If Not AccValidate_BudgetYear(txtYear203(0).Text, , True) Then
            mLock.UnlockUI
            If txtYear203(0).Visible And txtYear203(0).Enabled Then
               txtYear203(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtJrBgYear(0).Text, Label96.Caption, False) Then
            mLock.UnlockUI
            If txtJrBgYear(0).Visible And txtJrBgYear(0).Enabled Then
               txtJrBgYear(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(0), txtOrgName(0), "หน่วยงาน", False) Then
            mLock.UnlockUI
            If mskOrg(0).Visible And mskOrg(0).Enabled Then
               mskOrg(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      If Not accValidate_MonthYear_InBudgetYear(cboMonth(2), txtYear203(1), txtYear203(0), "เดือนปี", False) Then
            mLock.UnlockUI
            If cboMonth(2).Visible And cboMonth(2).Enabled Then
               cboMonth(2).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

'=============================================================================================
      Case "ACCR204", "ACCR205"
         If Not AccValidate_BudgetYear(txtYear205.Text, , True) Then
            mLock.UnlockUI
            If txtYear205.Visible And txtYear205.Enabled Then
               txtYear205.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
    '====== ค่าเช่าประจำเดือน / ปี
         mm = ""
         strMyFr = ""
         strMyTo = ""
         If cboMonth(3).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(3), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(0).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(0).Visible And txtRentYear(0).Enabled Then
                     txtRentYear(0).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyFr = Trim(txtRentYear(0).Text) & mm
         End If
      
         If cboMonth(4).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(4), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(1).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(1).Visible And txtRentYear(1).Enabled Then
                     txtRentYear(1).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyTo = Trim(txtRentYear(1).Text) & mm
         Else
            If cboMonth(3).Text <> "" Then
               cboMonth(4).Text = cboMonth(3).Text
               txtRentYear(1).Text = txtRentYear(0).Text
            End If
            strMyTo = strMyFr
         End If
      
         If val(strMyFr) > val(strMyTo) Then
               MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboMonth(3).Visible And cboMonth(3).Enabled Then
                  cboMonth(3).SetFocus
               End If
               GoTo BEFORE_EXIT
         End If
         
         '==== ศูนย์ฯ ผู้ให้เช่า
         If mskOrg(17).Text <> gConstOrgFormat And mskOrg(18).Text = gConstOrgFormat Then mskOrg(18).Text = mskOrg(17).Text
         If txtOrgName(17).Text <> "" And txtOrgName(18).Text = "" Then txtOrgName(18).Text = txtOrgName(17).Text
            
         If Not AccValidate_Org_FromTo_Ex(mskOrg(17), txtOrgName(17), mskOrg(18), txtOrgName(18), "ศูนย์ฯ ผู้ให้เช่า", "ศูนย์ฯ ผู้ให้เช่า (ถึง)", False, False, eERR) Then
                 mLock.UnlockUI
                 If eERR = ERR_TYPE_FROM Then
                    If mskOrg(17).Visible And mskOrg(17).Enabled Then
                       mskOrg(17).SetFocus
                    End If
                 Else
                    If mskOrg(18).Visible And mskOrg(18).Enabled Then
                       mskOrg(18).SetFocus
                    End If
                 End If
                 GoTo BEFORE_EXIT
         End If
        
        '==== ผู้เช่า
         If Not AccValidate_Renter_FromTo_ex(cboType(1), txtRenterCode(3), txtRenterCode(4), txtRenterName(3), txtRenterName(4), "ผู้เช่า", "ผู้เช่า (ถึง)", , eERR, False, False) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtRenterCode(3).Visible And txtRenterCode(3).Enabled Then
                  txtRenterCode(3).SetFocus
               End If
            Else
               If txtRenterCode(4).Visible And txtRenterCode(4).Enabled Then
                  txtRenterCode(4).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
                  
         If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), lblDate.Caption, lblDate.Caption & " (ถึง)", False, False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(2).Visible And mskDate(2).Enabled Then
                  mskDate(2).SetFocus
               End If
            Else
               If mskDate(3).Visible And mskDate(3).Enabled Then
                  mskDate(3).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
            
'=============================================================================================
      Case "ACCR206"
         If Not AccValidate_BudgetYear(txtYear206.Text, , True) Then
            mLock.UnlockUI
            If txtYear206.Visible And txtYear206.Enabled Then
               txtYear206.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Renter_FromTo_ex(cboType(2), txtRenterCode(5), txtRenterCode(6), txtRenterName(5), txtRenterName(6), "ผู้เช่า", "ผู้เช่า (ถึง)", , eERR, False) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtRenterCode(5).Visible And txtRenterCode(5).Enabled Then
                  txtRenterCode(5).SetFocus
               End If
            Else
               If txtRenterCode(6).Visible And txtRenterCode(6).Enabled Then
                  txtRenterCode(6).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
           '====== ค่าเช่าประจำเดือน / ปี
         mm = ""
         strMyFr = ""
         strMyTo = ""
         If cboMonth(5).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(5), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(2).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(2).Visible And txtRentYear(2).Enabled Then
                     txtRentYear(2).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyFr = Trim(txtRentYear(2).Text) & mm
         End If
      
         If cboMonth(6).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(6), mm)
            mm = Format$(val(mm), "00")
            If txtRentYear(3).Text = "" Then
                  MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
                  mLock.UnlockUI
                  If txtRentYear(3).Visible And txtRentYear(3).Enabled Then
                     txtRentYear(3).SetFocus
                  End If
                  GoTo BEFORE_EXIT
            End If
      
            strMyTo = Trim(txtRentYear(3).Text) & mm
         Else
            If cboMonth(5).Text <> "" Then
               cboMonth(6).Text = cboMonth(5).Text
               txtRentYear(3).Text = txtRentYear(2).Text
            End If
            strMyTo = strMyFr
         End If
      
         If val(strMyFr) > val(strMyTo) Then
               MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboMonth(5).Visible And cboMonth(5).Enabled Then
                  cboMonth(5).SetFocus
               End If
               GoTo BEFORE_EXIT
         End If
         
         '==== ศูนย์ฯ ผู้ให้เช่า
         If mskOrg(19).Text <> gConstOrgFormat And mskOrg(20).Text = gConstOrgFormat Then mskOrg(20).Text = mskOrg(19).Text
         If txtOrgName(19).Text <> "" And txtOrgName(20).Text = "" Then txtOrgName(20).Text = txtOrgName(19).Text
            
         If Not AccValidate_Org_FromTo_Ex(mskOrg(19), txtOrgName(19), mskOrg(20), txtOrgName(20), "ศูนย์ฯ ผู้ให้เช่า", "ศูนย์ฯ ผู้ให้เช่า (ถึง)", False, False, eERR) Then
                 mLock.UnlockUI
                 If eERR = ERR_TYPE_FROM Then
                    If mskOrg(19).Visible And mskOrg(19).Enabled Then
                       mskOrg(19).SetFocus
                    End If
                 Else
                    If mskOrg(20).Visible And mskOrg(20).Enabled Then
                       mskOrg(20).SetFocus
                    End If
                 End If
                 GoTo BEFORE_EXIT
         End If
         
'=============================================================================================
      Case "ACCR207", "ACCR208", "ACCR218", "ACCR220", "ACCR221"
         If Not AccValidate_BudgetYear(txtYear207.Text, Label18.Caption, True) Then
            mLock.UnlockUI
            If txtYear207.Visible And txtYear207.Enabled Then
               txtYear207.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtRecBgYear(2).Text, Label97.Caption, False) Then
            mLock.UnlockUI
            If txtRecBgYear(2).Visible And txtRecBgYear(2).Enabled Then
               txtRecBgYear(2).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(1), txtOrgName(1), mskOrg(2), txtOrgName(2), "หน่วยงาน", "หน่วยงาน (ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(1).Visible And mskOrg(1).Enabled Then
                  mskOrg(1).SetFocus
               End If
            Else
               If mskOrg(2).Visible And mskOrg(2).Enabled Then
                  mskOrg(2).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mCurrentReport <> "ACCR220" Then
            If Not AccValidate_Date_FromTo_Ex(mskDate(5), mskDate(6), "วันที่", "วันที่ (ถึง)", , , , eERR) Then
               mLock.UnlockUI
               If eERR = ERR_TYPE_FROM Then
                  If mskDate(5).Visible And mskDate(5).Enabled Then
                     mskDate(5).SetFocus
                  End If
               Else
                  If mskDate(6).Visible And mskDate(6).Enabled Then
                     mskDate(6).SetFocus
                  End If
               End If
               GoTo BEFORE_EXIT
            End If
            
            If cboDateType.Text = "" Then
               MsgBox GetMsg(Missing_Data, Label80.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboDateType.Visible And cboDateType.Enabled Then
                  cboDateType.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      
'=============================================================================================
      Case "ACCR209"
         If Not AccValidate_BudgetYear(txtYear209.Text, Label22.Caption, True) Then
            mLock.UnlockUI
            If txtYear209.Visible And txtYear209.Enabled Then
               txtYear209.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtRecBgYear(3).Text, lblRecBgYear(2).Caption, False) Then
            mLock.UnlockUI
            If txtRecBgYear(3).Visible And txtRecBgYear(3).Enabled Then
               txtRecBgYear(3).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(3), txtOrgName(3), mskOrg(4), txtOrgName(4), "หน่วยงาน", "หน่วยงาน (ถึง)", , , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(3).Visible And mskOrg(3).Enabled Then
                  mskOrg(3).SetFocus
               End If
            Else
               If mskOrg(4).Visible And mskOrg(4).Enabled Then
                  mskOrg(4).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
'=============================================================================================
      Case "ACCR210"
         If Not AccValidate_BudgetYear(txtYear210.Text, Label24.Caption, True) Then
            mLock.UnlockUI
            If txtYear210.Visible And txtYear210.Enabled Then
               txtYear210.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtRecBgYear(4).Text, lblRecBgYear(3).Caption, False) Then
            mLock.UnlockUI
            If txtRecBgYear(4).Visible And txtRecBgYear(4).Enabled Then
               txtRecBgYear(4).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(7), txtOrgName(7), mskOrg(8), txtOrgName(8), "ลูกหนี้ของหน่วยงาน (จาก)", "ลูกหนี้ของหน่วยงาน (ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(7).Visible And mskOrg(7).Enabled Then
                  mskOrg(7).SetFocus
               End If
            Else
               If mskOrg(8).Visible And mskOrg(8).Enabled Then
                  mskOrg(8).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_TextBox_FromTo(txtPaySeqNoFrom, txtPaySeqNoTo, "งวดที่", "งวดที่ (ถึง)", False, False, TextBoxStyle_Number, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtPaySeqNoFrom.Visible And txtPaySeqNoFrom.Enabled Then
                  txtPaySeqNoFrom.SetFocus
               End If
            Else
               If txtPaySeqNoTo.Visible And txtPaySeqNoTo.Enabled Then
                  txtPaySeqNoTo.SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
      
'=============================================================================================
      Case "ACCR211", "ACCR217"
         If Not AccValidate_BudgetYear(txtYear211.Text, Label32.Caption, True) Then
            mLock.UnlockUI
            If txtYear211.Visible And txtYear211.Enabled Then
               txtYear211.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtRecBgYear(5).Text, lblRecBgYear(4).Caption, False) Then
            mLock.UnlockUI
            If txtRecBgYear(5).Visible And txtRecBgYear(5).Enabled Then
               txtRecBgYear(5).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(4), mskDate(7), "วันที่นำส่ง", "วันที่ (ถึง)", , , , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(4).Visible And mskDate(4).Enabled Then
                  mskDate(4).SetFocus
               End If
            Else
               If mskDate(7).Visible And mskDate(7).Enabled Then
                  mskDate(7).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(5), txtOrgName(5), mskOrg(6), txtOrgName(6), "หน่วยงาน", "หน่วยงาน (ถึง)", , , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(5).Visible And mskOrg(5).Enabled Then
                  mskOrg(5).SetFocus
               End If
            Else
               If mskOrg(6).Visible And mskOrg(6).Enabled Then
                  mskOrg(6).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
               
'=============================================================================================
      Case "ACCR212"
         If Not AccValidate_BudgetYear(txtYear212.Text, , True) Then
            mLock.UnlockUI
            If txtYear212.Visible And txtYear212.Enabled Then
               txtYear212.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(9), txtOrgName(9), mskOrg(10), txtOrgName(10), "ลูกหนี้ของหน่วยงาน", "ลูกหนี้ของหน่วยงาน (ถึง)", True, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(9).Visible And mskOrg(9).Enabled Then
                  mskOrg(9).SetFocus
               End If
            Else
               If mskOrg(10).Visible And mskOrg(10).Enabled Then
                  mskOrg(10).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Renter_Ex(cboType(3), txtRenterCode(7), txtRenterName(7), "ผู้เช่า", , , False) Then
            mLock.UnlockUI
            If txtRenterCode(7).Visible And txtRenterCode(7).Enabled Then
               txtRenterCode(7).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
'=============================================================================================
      Case "ACCR213"
         If Not AccValidate_BudgetYear(txtYear213.Text, , True) Then
            mLock.UnlockUI
            If txtYear213.Visible And txtYear213.Enabled Then
               txtYear213.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(11), txtOrgName(11), "ศูนย์ฯ ผู้ให้เช่า", False) Then
            mLock.UnlockUI
            If mskOrg(11).Visible And mskOrg(11).Enabled Then
               mskOrg(11).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Renter_Ex(cboType(4), txtRenterCode(8), txtRenterName(8), "ผู้เช่า") Then
            mLock.UnlockUI
            If txtRenterCode(8).Visible And txtRenterCode(8).Enabled Then
               txtRenterCode(8).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(8), mskDate(9), "วันที่เอกสาร", "วันที่เอกสาร (ถึง)", , , , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(8).Visible And mskDate(8).Enabled Then
                  mskDate(8).SetFocus
               End If
            Else
               If mskDate(9).Visible And mskDate(9).Enabled Then
                  mskDate(9).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
'=============================================================================================
      Case "ACCR214"
         If Not AccValidate_BudgetYear(txtBgYear214.Text, , True) Then
            mLock.UnlockUI
            If txtBgYear214.Visible And txtBgYear214.Enabled Then
               txtBgYear214.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                  
         If Not AccValidate_Org_FromTo_Ex(mskOrg(12), txtOrgName(12), mskOrg(25), txtOrgName(25), "หน่วยงาน", "ถึง", True, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(12).Visible And mskOrg(12).Enabled Then
                  mskOrg(12).SetFocus
               End If
            Else
               If mskOrg(25).Visible And mskOrg(25).Enabled Then
                  mskOrg(25).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(18).Text <> gConstMskDate And mskDate(19).Text = gConstMskDate Then
            mskDate(19).Text = mskDate(18).Text
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(18), mskDate(19), "วันที่รับเงิน", "วันที่รับเงิน (ถึง)", False, False, False, eERR) Then
             mLock.UnlockUI
             If eERR = ERR_TYPE_FROM Then
                If mskDate(18).Visible And mskDate(18).Enabled Then
                   mskDate(18).SetFocus
                End If
             Else
                If mskDate(19).Visible And mskDate(19).Enabled Then
                   mskDate(19).SetFocus
                End If
             End If
             GoTo BEFORE_EXIT
          End If
          
'=============================================================================================
   Case "ACCR215", "ACCR216"
         If Not AccValidate_BudgetYear(txtYear215.Text, , True) Then
            mLock.UnlockUI
            If txtYear215.Visible And txtYear215.Enabled Then
               txtYear215.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(10).Text <> gConstMskDate And mskDate(11).Text = gConstMskDate Then
            mskDate(11).Text = mskDate(10).Text
         End If
                 
         If Not AccValidate_Date_FromTo_Ex(mskDate(10), mskDate(11), "วันที่รับเงิน", "วันที่รับเงิน (ถึง)", False, False, False, eERR) Then
             mLock.UnlockUI
             If eERR = ERR_TYPE_FROM Then
                If mskDate(10).Visible And mskDate(10).Enabled Then
                   mskDate(10).SetFocus
                End If
             Else
                If mskDate(11).Visible And mskDate(11).Enabled Then
                   mskDate(11).SetFocus
                End If
             End If
             GoTo BEFORE_EXIT
          End If
         
         If mskOrg(13).Text <> gConstOrgFormat And mskOrg(14).Text = gConstOrgFormat Then
            mskOrg(14).Text = mskOrg(13).Text
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(13), txtOrgName(13), mskOrg(14), txtOrgName(14), "หน่วยงานต้นสังกัด (Pool)", "ถึง", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(13).Visible And mskOrg(13).Enabled Then
                  mskOrg(13).SetFocus
               End If
            Else
               If mskOrg(14).Visible And mskOrg(14).Enabled Then
                  mskOrg(14).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
        '==== ผู้เช่า
         If Not AccValidate_Renter_FromTo_ex(cboType(5), txtRenterCode(9), txtRenterCode(10), txtRenterName(9), txtRenterName(10), "ผู้เช่า", "ผู้เช่า (ถึง)", , eERR, False, False) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtRenterCode(9).Visible And txtRenterCode(9).Enabled Then
                  txtRenterCode(9).SetFocus
               End If
            Else
               If txtRenterCode(10).Visible And txtRenterCode(10).Enabled Then
                  txtRenterCode(10).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
             '====== ค่าเช่าประจำเดือน / ปี
        If mCurrentReport = "ACCR215" Then
            If cboRentMMType.Text = "ค่าเช่าประจำเดือนตามการใช้งาน" And cboMonth(7).Text = "" Then
               MsgBox GetMsg(Missing_Data, "เดือนและปี"), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If cboMonth(7).Visible And cboMonth(7).Enabled Then
                  cboMonth(7).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            If cboRentMMType.Text = "ค่าเช่าประจำเดือนตามวันที่หนังสือ" And mskDate(16).Text = gConstMskDate Then
               MsgBox GetMsg(Missing_Data, "วันที่หนังสือ"), vbExclamation, MSG_TITLE_EXCLAMATION
               mLock.UnlockUI
               If mskDate(16).Visible And mskDate(16).Enabled Then
                  mskDate(16).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
        End If
        
        If cboRentMMType.Text <> "ค่าเช่าประจำเดือนตามวันที่หนังสือ" Then
           mm = ""
           strMyFr = ""
           strMyTo = ""
           If cboMonth(7).Text <> "" Then
              Call GetIndexOfCboMonth(cboMonth(7), mm)
              mm = Format$(val(mm), "00")
              If txtRentYear(4).Text = "" Then
                    MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
                    mLock.UnlockUI
                    If txtRentYear(4).Visible And txtRentYear(4).Enabled Then
                       txtRentYear(4).SetFocus
                    End If
                    GoTo BEFORE_EXIT
              End If
        
              strMyFr = Trim(txtRentYear(4).Text) & mm
           End If
        
           If cboMonth(8).Text <> "" Then
              Call GetIndexOfCboMonth(cboMonth(8), mm)
              mm = Format$(val(mm), "00")
              If txtRentYear(5).Text = "" Then
                    MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
                    mLock.UnlockUI
                    If txtRentYear(5).Visible And txtRentYear(5).Enabled Then
                       txtRentYear(5).SetFocus
                    End If
                    GoTo BEFORE_EXIT
              End If
        
              strMyTo = Trim(txtRentYear(5).Text) & mm
           Else
              If cboMonth(7).Text <> "" Then
                 cboMonth(8).Text = cboMonth(7).Text
                 txtRentYear(5).Text = txtRentYear(4).Text
              End If
              strMyTo = strMyFr
           End If
        
           If val(strMyFr) > val(strMyTo) Then
                 MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
                 mLock.UnlockUI
                 If cboMonth(7).Visible And cboMonth(7).Enabled Then
                    cboMonth(7).SetFocus
                 End If
                 GoTo BEFORE_EXIT
           End If

        End If
        
        If mskDate(16).Text <> gConstMskDate And mskDate(17).Text = gConstMskDate Then
           mskDate(17).Text = mskDate(16).Text
        End If
        
        If Not AccValidate_Date_FromTo_Ex(mskDate(16), mskDate(17), "วันที่หนังสือ", "วันที่หนังสือ (ถึง)", False, False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(16).Visible And mskDate(16).Enabled Then
                  mskDate(16).SetFocus
               End If
            Else
               If mskDate(17).Visible And mskDate(17).Enabled Then
                  mskDate(17).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
        
         
   '=============================================================================================
   Case "ACCR219"
         If Not AccValidate_BudgetYear(txtYear219.Text, , True) Then
            mLock.UnlockUI
            If txtYear219.Visible And txtYear219.Enabled Then
               txtYear219.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(23), txtOrgName(23), mskOrg(24), txtOrgName(24), "หน่วยงาน", "หน่วยงาน (ถึง)", False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(23).Visible And mskOrg(23).Enabled Then
                  mskOrg(23).SetFocus
               End If
            Else
               If mskOrg(24).Visible And mskOrg(24).Enabled Then
                  mskOrg(24).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(14), mskDate(15), "วันที่", "วันที่ (ถึง)", , , , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(14).Visible And mskDate(14).Enabled Then
                  mskDate(14).SetFocus
               End If
            Else
               If mskDate(15).Visible And mskDate(15).Enabled Then
                  mskDate(15).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
   
         '=============================================================================================
      Case "ACCR222"
         '==== ปีงบประมาณ ====
         If Not AccValidate_BudgetYear(txtYear222.Text, lblYear222.Caption, True) Then
            mLock.UnlockUI
            If txtYear222.Visible And txtYear222.Enabled Then
               txtYear222.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         '==== สิ้นสุด ณ วันที่ ====
'         If Not AccValidate_Date(mskDate(20), lblDate222.Caption, False) Then
'            mLock.UnlockUI
'            mskDate(20).SetFocus
'            GoTo BEFORE_EXIT
'         End If
         
         If Not AccValidate_Date_InBudgetYear(mskDate(20).Text, txtYear222.Text, "สิ้นสุด ณ วันที่ ", False) Then
            mLock.UnlockUI
            mskDate(20).SetFocus
            GoTo BEFORE_EXIT
         End If

            '==== หน่วยงาน ====
         If mskOrg(26).Text <> gConstOrgFormat And mskOrg(27).Text = gConstOrgFormat Then mskOrg(27).Text = mskOrg(26).Text
         If txtOrgName(26).Text <> "" And txtOrgName(27).Text = "" Then txtOrgName(27).Text = txtOrgName(26).Text
            
         If Not AccValidate_Org_FromTo_Ex(mskOrg(26), txtOrgName(26), mskOrg(27), txtOrgName(27), lblOrg222Fr.Caption, lblOrg222Fr.Caption & " (ถึง)", False, False, eERR) Then
                 mLock.UnlockUI
                 If eERR = ERR_TYPE_FROM Then
                    If mskOrg(26).Visible And mskOrg(26).Enabled Then
                       mskOrg(26).SetFocus
                    End If
                 Else
                    If mskOrg(27).Visible And mskOrg(27).Enabled Then
                       mskOrg(27).SetFocus
                    End If
                 End If
                 GoTo BEFORE_EXIT
         End If
         
         
   End Select
   
   ValidateData_Preview = True

BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Preview")
   err.Raise gErrhandler.LastErrNo, "ValidateData_Preview", gErrhandler.LastErrMsg
End Function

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
   err.Raise gErrhandler.LastErrNo, "SetTreePermission", gErrhandler.LastErrMsg
End Sub

Private Function ProcessReport() As Boolean
On Error GoTo ErrHandle

   Dim sMonthFrom As String
   Dim sMonthTo As String
   Dim sRenterType As String
   Dim sDateFrom As String
   Dim sDateTo As String
   Dim sPeriod As String
   Dim sTmp As String
   Dim sTmp2 As String
   Dim sRentYyyyMmFr As String
   Dim sRentYyyyMmTo As String
   Dim sRentYyMmNameFr As String
   Dim sRentYyMmNameTo As String
   
   Dim cls As Object
   Dim pSuccess As Boolean
   Dim sOrgTask As String
   
   ProcessReport = False
   
   Select Case mCurrentReport
      
      Case "ACCR201"
         If cboType(0).listindex = 0 Then
            sRenterType = RENTER_TYPE_CODE_A
         ElseIf cboType(0).listindex = 1 Then
           sRenterType = RENTER_TYPE_CODE_B
         ElseIf cboType(0).listindex = 2 Then
            sRenterType = RENTER_TYPE_CODE_C
         ElseIf cboType(0).listindex = 3 Then
            sRenterType = RENTER_TYPE_CODE_D
         End If

         If cboMonth(0).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(0), sMonthFrom)
            sMonthFrom = Format$(val(sMonthFrom), "00")
            sRentYyyyMmFr = Trim(txtYearFrom201.Text) & sMonthFrom
         End If
         
         If cboMonth(1).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(1), sMonthTo)
            sMonthTo = Format$(val(sMonthTo), "00")
            sRentYyyyMmTo = Trim(txtYearTo201.Text) & sMonthTo
         End If
         
         Set rpt = New clsRptACCR201
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(cboMonth(0).Text, "MONTH_FROM")
         Call rpt.AddParam(Trim$(txtYearFrom201.Text), "YEAR_FROM")
         Call rpt.AddParam(cboMonth(1).Text, "MONTH_TO")
         Call rpt.AddParam(Trim$(txtYearTo201.Text), "YEAR_TO")
         Call rpt.AddParam(Trim$(txtYear201.Text), "BUDGET_YEAR")
         Call rpt.AddParam(Trim$(txtRecBgYear(0).Text), "JR_RCP_BG_YEAR")
         Call rpt.AddParam(sRentYyyyMmFr, "YEAR_MONTH_FR")
         Call rpt.AddParam(sRentYyyyMmTo, "YEAR_MONTH_TO")
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(Trim$(txtRenterCode(0).Text), "RENTER_CODE_FROM")
         Call rpt.AddParam(Trim$(txtRenterName(0).Text), "RENTER_NAME_FROM")
         Call rpt.AddParam(Trim$(txtRenterCode(1).Text), "RENTER_CODE_TO")
         Call rpt.AddParam(mskOrg(15).Text, "RENT_ORG_FR")
         Call rpt.AddParam(mskOrg(16).Text, "RENT_ORG_TO")
         Call rpt.AddParam(txtOrgName(15).Text, "RENT_ORG_NAME")
         
'====================================================================================
      Case "ACCR202"
          If cboType202.listindex = 0 Then
            sRenterType = RENTER_TYPE_CODE_A
         ElseIf cboType202.listindex = 1 Then
           sRenterType = RENTER_TYPE_CODE_B
         ElseIf cboType202.listindex = 2 Then
            sRenterType = RENTER_TYPE_CODE_C
         ElseIf cboType202.listindex = 3 Then
            sRenterType = RENTER_TYPE_CODE_D
         End If
         
         sDateFrom = mskDate(0).Text
         sDateTo = mskDate(1).Text
         
         Set rpt = New clsRptACCR202
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear202.Text, "BUDGET_YEAR") ' ปีงบประมาณ
         ' ศูนย์ผู้ให้เช่า
         Call rpt.AddParam(Unformat_Org(mskOrg(21).Text), "RENT_ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(22).Text), "RENT_ORG_CODE_TO")
         Call rpt.AddParam(txtOrgName(21).Text, "RENT_ORG_NAME_FR")
         Call rpt.AddParam(txtOrgName(22).Text, "RENT_ORG_NAME_TO")
         ' ผู้เช่า
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(cboType202.Text, "RENTER_TYPE_NAME")
         Call rpt.AddParam(txtRenterCode(2).Text, "RENTER_CODE_FR")
         Call rpt.AddParam(txtRenterName(2).Text, "RENTER_NAME_FR")
         Call rpt.AddParam(txtRenterCode(11).Text, "RENTER_CODE_TO")
         Call rpt.AddParam(txtRenterName(11).Text, "RENTER_NAME_TO")
         'วันที่แจ้งหนี้
         Call rpt.AddParam(sDateFrom, "DATE_FROM")
         Call rpt.AddParam(sDateTo, "DATE_TO")
         'วันที่หนังสือ
         Call rpt.AddParam(mskDate(12).Text, "SK_DATE_FR")
         Call rpt.AddParam(mskDate(13).Text, "SK_DATE_TO")
         ' ประเภทงาน
         Select Case cboOrgTask(0).listindex
            Case 0: sOrgTask = ""
            Case 1: sOrgTask = "B"   ' งานบำรุง
            Case 2: sOrgTask = "K"   ' งานก่อสร้าง
            Case Else: sOrgTask = ""
         End Select
         Call rpt.AddParam(sOrgTask, "ORG_TASK")
         Call rpt.AddParam(cboOrgTask(0).Text, "ORG_TASK_NAME")
         ' ค่าเช่าประจำเดือน / ปี
         If cboMonth(9).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(9), sMonthFrom)
            sMonthFrom = Format$(val(sMonthFrom), "00")
            sRentYyyyMmFr = Trim(txtRentYear(6).Text) & sMonthFrom
            sRentYyMmNameFr = cboMonth(9).Text & " " & Trim(txtRentYear(6).Text)
         End If
         
         If cboMonth(10).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(10), sMonthTo)
            sMonthTo = Format$(val(sMonthTo), "00")
            sRentYyyyMmTo = Trim(txtRentYear(7).Text) & sMonthTo
            sRentYyMmNameTo = cboMonth(10).Text & " " & Trim(txtRentYear(7).Text)
         End If
         Call rpt.AddParam(sRentYyyyMmFr, "RENT_YYYY_MM_FR")
         Call rpt.AddParam(sRentYyyyMmTo, "RENT_YYYY_MM_TO")
         Call rpt.AddParam(sRentYyMmNameFr, "RENT_YY_MM_NAME_FR")
         Call rpt.AddParam(sRentYyMmNameTo, "RENT_YY_MM_NAME_TO")
         Call rpt.AddParam(Trim$(txtRecBgYear(1).Text), "JR_RCP_BG_YEAR")
         
'====================================================================================
      Case "ACCR203"
         Call GetIndexOfCboBudgetMonth(cboMonth(2), sMonthFrom)
         If Trim(txtYear203(1).Text) <> "" And sMonthFrom <> "" Then
            sDateFrom = val(txtYear203(1).Text) - 543
            sDateFrom = sDateFrom & sMonthFrom
         Else
            sDateFrom = ""
         End If
         
         Set rpt = New clsRptACCR203
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear203(0).Text, "BUDGET_YEAR")
         Call rpt.AddParam(Trim$(txtJrBgYear(0).Text), "JR_BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(0).tag, "ORG_ID")
         Call rpt.AddParam(mskOrg(0).Text, "ORG_CODE")
         Call rpt.AddParam(txtOrgName(0).Text, "ORG_NAME")
         Call rpt.AddParam(cboMonth(2).Text, "MONTH")
         Call rpt.AddParam(txtYear203(1).Text, "YEAR")
         Call rpt.AddParam(sDateFrom, "YYYYMM")
         Call rpt.AddParam(cboOrderBy.listindex + 1, "ORDER_BY")
'====================================================================================
      Case "ACCR204", "ACCR205"
        Dim serviceOption As String
         If cboType(1).listindex = 0 Then
            sRenterType = RENTER_TYPE_CODE_A
         ElseIf cboType(1).listindex = 1 Then
           sRenterType = RENTER_TYPE_CODE_B
         ElseIf cboType(1).listindex = 2 Then
            sRenterType = RENTER_TYPE_CODE_C
         ElseIf cboType(1).listindex = 3 Then
            sRenterType = RENTER_TYPE_CODE_D
         End If

         If cboMonth(3).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(3), sMonthFrom)
            sMonthFrom = Format$(val(sMonthFrom), "00")
            sRentYyyyMmFr = Trim(txtRentYear(0).Text) & sMonthFrom
            sRentYyMmNameFr = cboMonth(3).Text & " " & Trim(txtRentYear(0).Text)
         End If
         
         If cboMonth(4).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(4), sMonthTo)
            sMonthTo = Format$(val(sMonthTo), "00")
            sRentYyyyMmTo = Trim(txtRentYear(1).Text) & sMonthTo
            sRentYyMmNameTo = cboMonth(4).Text & " " & Trim(txtRentYear(1).Text)
         End If
      
         Select Case cboOrgTask(0).listindex
            Case 0: sOrgTask = ""
            Case 1: sOrgTask = "B"   ' งานบำรุง
            Case 2: sOrgTask = "K"   ' งานก่อสร้าง
            Case Else: sOrgTask = ""
         End Select
         
         serviceOption = IIf(chkSummary.value = 1, "S", "D")
   
         Select Case mCurrentReport
            Case "ACCR204"
               If serviceOption = "S" Then
                    Set rpt = New clsRptACCR204_1
               Else
                    Set rpt = New clsRptACCR204
               End If
               
            Case "ACCR205"
               Set rpt = New clsRptACCR205
               
         End Select
         
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear205.Text, "BUDGET_YEAR")
         Call rpt.AddParam(Unformat_Org(mskOrg(17).Text), "RENT_ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(18).Text), "RENT_ORG_CODE_TO")
         Call rpt.AddParam(txtOrgName(17).Text, "RENT_ORG_NAME_FR")
         Call rpt.AddParam(txtOrgName(18).Text, "RENT_ORG_NAME_TO")
         Call rpt.AddParam(sRentYyyyMmFr, "RENT_YYYY_MM_FR")
         Call rpt.AddParam(sRentYyyyMmTo, "RENT_YYYY_MM_TO")
         Call rpt.AddParam(sRentYyMmNameFr, "RENT_YY_MM_NAME_FR")
         Call rpt.AddParam(sRentYyMmNameTo, "RENT_YY_MM_NAME_TO")
         Call rpt.AddParam(txtRenterCode(3).Text, "RENTER_CODE_FROM")
         Call rpt.AddParam(txtRenterName(3).Text, "RENTER_NAME_FROM")
         Call rpt.AddParam(txtRenterCode(4).Text, "RENTER_CODE_TO")
         Call rpt.AddParam(txtRenterName(4).Text, "RENTER_NAME_TO")
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(mskDate(2).Text, "DATE_FROM")
         Call rpt.AddParam(mskDate(3).Text, "DATE_TO")
         Call rpt.AddParam(sOrgTask, "ORG_TASK")
         Call rpt.AddParam(serviceOption, "SERVICE_OPTION")
         
'====================================================================================
      Case "ACCR206"
         If cboType(2).listindex = 0 Then
            sRenterType = RENTER_TYPE_CODE_A
         ElseIf cboType(2).listindex = 1 Then
           sRenterType = RENTER_TYPE_CODE_B
         ElseIf cboType(2).listindex = 2 Then
            sRenterType = RENTER_TYPE_CODE_C
         ElseIf cboType(2).listindex = 3 Then
            sRenterType = RENTER_TYPE_CODE_D
         End If
         
         Select Case cboOrgTask(1).listindex
            Case 0: sOrgTask = ""
            Case 1: sOrgTask = "B"   ' งานบำรุง
            Case 2: sOrgTask = "K"   ' งานก่อสร้าง
            Case Else: sOrgTask = ""
         End Select
         
           If cboMonth(5).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(5), sMonthFrom)
            sMonthFrom = Format$(val(sMonthFrom), "00")
            sRentYyyyMmFr = Trim(txtRentYear(2).Text) & sMonthFrom
            sRentYyMmNameFr = cboMonth(5).Text & " " & Trim(txtRentYear(2).Text)
         End If
         
         If cboMonth(6).Text <> "" Then
            Call GetIndexOfCboMonth(cboMonth(6), sMonthTo)
            sMonthTo = Format$(val(sMonthTo), "00")
            sRentYyyyMmTo = Trim(txtRentYear(3).Text) & sMonthTo
            sRentYyMmNameTo = cboMonth(6).Text & " " & Trim(txtRentYear(3).Text)
         End If
         
         Set rpt = New clsRptACCR206
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear206.Text, "BUDGET_YEAR")
         Call rpt.AddParam(txtRenterCode(5).Text, "RENTER_CODE_FR")
         Call rpt.AddParam(txtRenterName(5).Text, "RENTER_NAME_FR")
         Call rpt.AddParam(txtRenterCode(6).Text, "RENTER_CODE_TO")
         Call rpt.AddParam(txtRenterName(6).Text, "RENTER_NAME_TO")
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(Unformat_Org(mskOrg(19).Text), "RENT_ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(20).Text), "RENT_ORG_CODE_TO")
         Call rpt.AddParam(txtOrgName(19).Text, "RENT_ORG_NAME_FR")
         Call rpt.AddParam(txtOrgName(20).Text, "RENT_ORG_NAME_TO")
         Call rpt.AddParam(sRentYyyyMmFr, "RENT_YYYY_MM_FR")
         Call rpt.AddParam(sRentYyyyMmTo, "RENT_YYYY_MM_TO")
         Call rpt.AddParam(sRentYyMmNameFr, "RENT_YY_MM_NAME_FR")
         Call rpt.AddParam(sRentYyMmNameTo, "RENT_YY_MM_NAME_TO")
         Call rpt.AddParam(sOrgTask, "ORG_TASK")
         
'====================================================================================
      Case "ACCR207", "ACCR208", "ACCR218", "ACCR220", "ACCR221"
         Dim sRepatriateType As String
         Dim sDocStatus As String
         Dim sRevenueTypeID As String
         Dim sDateType As String
         Dim sBgYearType As String
         
         If mCurrentReport = "ACCR207" Then
            Set rpt = New clsRptACCR207
         ElseIf mCurrentReport = "ACCR208" Then
            Set rpt = New clsRptACCR208
         ElseIf mCurrentReport = "ACCR218" Then
            Set rpt = New clsRptACCR218
        ElseIf mCurrentReport = "ACCR220" Then
            Set rpt = New clsRptACCR223
         ElseIf mCurrentReport = "ACCR221" Then
            Set rpt = New clsRptACCR224
        End If
         
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(Trim$(txtYear207.Text), "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(1).Text, "ORG_CODE_FROM")
         Call rpt.AddParam(txtOrgName(1).Text, "ORG_NAME_FROM")
         Call rpt.AddParam(mskOrg(2).Text, "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgName(2).Text, "ORG_NAME_TO")
         
         If mCurrentReport = "ACCR220" Then
            Select Case cboBgYearType.listindex
               Case 0: sBgYearType = "W"    'ปีงบประมาณที่ขอถอนคืน
               Case 1: sBgYearType = "R"     'ปีงบประมาณต้นเรื่อง
            End Select
            
            Select Case cboRepatriateType.listindex
               Case 0: sRepatriateType = "I"       'ส่งคืนเข้าบัญชีหน่วยงาน
               Case 1: sRepatriateType = "P"     'ส่งคืนเข้ารายได้แผ่นดิน
               Case 2: sRepatriateType = "C"     'ส่งคืนเจ้าหนี้เงินประกันสัญญา
               Case Else: sRepatriateType = ""
            End Select
            
            Select Case cboDocStatus.listindex
               Case 0: sDocStatus = "1"       'อยู่ระหว่างดำเนินการเบิกจ่าย
               Case 1: sDocStatus = "2"     'จ่ายคืนหน่วยงาน/คลังแล้ว
               Case 2: sDocStatus = "3"      'ไม่อนุมัติให้ถอนคืน
               Case Else: sDocStatus = ""
            End Select
            
            Select Case cboRevenueType.listindex
              Case 0:   sRevenueTypeID = ""
              Case 1:   sRevenueTypeID = REVENUE_TYPE_A20
              Case 2:   sRevenueTypeID = REVENUE_TYPE_A21
              Case 3:   sRevenueTypeID = REVENUE_TYPE_A41
              Case 4:   sRevenueTypeID = REVENUE_TYPE_A22
              Case 5:   sRevenueTypeID = REVENUE_TYPE_A23
              Case 6:   sRevenueTypeID = REVENUE_TYPE_A38
              Case 7:   sRevenueTypeID = REVENUE_TYPE_A43
              Case 8:   sRevenueTypeID = REVENUE_TYPE_A39
              Case 9:   sRevenueTypeID = REVENUE_TYPE_A24
              Case 10:   sRevenueTypeID = REVENUE_TYPE_A25
              Case 11:  sRevenueTypeID = REVENUE_TYPE_A33
              Case 12:   sRevenueTypeID = REVENUE_TYPE_A26
              Case 13:  sRevenueTypeID = REVENUE_TYPE_A27
              Case 14:  sRevenueTypeID = REVENUE_TYPE_A28
              Case 15:  sRevenueTypeID = REVENUE_TYPE_A36
              Case 16:  sRevenueTypeID = REVENUE_TYPE_A42
              Case 17:  sRevenueTypeID = REVENUE_TYPE_A37
              Case 18:  sRevenueTypeID = REVENUE_TYPE_A29
              Case 19:  sRevenueTypeID = REVENUE_TYPE_A30
              Case 20:   sRevenueTypeID = REVENUE_TYPE_A34
              Case 21:   sRevenueTypeID = REVENUE_TYPE_A35
              Case Else
                 sRevenueTypeID = ""
            End Select
            
             Call rpt.AddParam(sBgYearType, "BG_YEAR_TYPE")
             Call rpt.AddParam(sRepatriateType, "REPATRIATE_TYPE")
             Call rpt.AddParam(cboRepatriateType.Text, "REPATRIATE_TYPE_NAME")
             Call rpt.AddParam(sDocStatus, "DOC_STATUS")
             Call rpt.AddParam(cboDocStatus.Text, "DOC_STATUS_NAME")
             Call rpt.AddParam(sRevenueTypeID, "REVENUE_TYPE_ID")
             Call rpt.AddParam(cboRevenueType.Text, "REVENUE_TYPE_NAME")
             Call rpt.AddParam(Trim$(txtRecBgYear(2).Text), "REC_BG_YEAR")
            
        Else
             Call rpt.AddParam(Trim$(txtRecBgYear(2).Text), "JR_RCP_BG_YEAR")
             Call rpt.AddParam(mskDate(5).Text, "DATE_FROM")
             Call rpt.AddParam(mskDate(6).Text, "DATE_TO")
             
             Select Case cboDateType.listindex
               Case 0: sDateType = "R"     'วันที่ใบเสร็จรับเงิน
               Case 1: sDateType = "G"     'วันที่เงินเข้าในระบบ GFMIS
               Case Else: sDateType = "R"
             End Select
             
             Call rpt.AddParam(sDateType, "DATE_TYPE")
             Call rpt.AddParam(cboDateType.Text, "DATE_TYPE_NAME")
             
        End If

'====================================================================================
      Case "ACCR209"
         Dim rptFormat As String
         Select Case cboFormat.listindex
            Case 0
               rptFormat = "1"
            Case Else
               rptFormat = "2"
         End Select
         
         If rptFormat = "1" Then
                Set rpt = New clsRptACCR209
         Else
                Set rpt = New clsRptACCR209_2
         End If
         
         Select Case cboPeriod.listindex
            Case 0
               sPeriod = 1
            Case 1
               sPeriod = 2
            Case Else
               sPeriod = ""
         End Select
         
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(Trim$(txtYear209.Text), "BUDGET_YEAR")
         Call rpt.AddParam(Trim$(txtRecBgYear(3).Text), "JR_RCP_BG_YEAR")
         Call rpt.AddParam(mskOrg(3).Text, "ORG_CODE_FROM")
         Call rpt.AddParam(txtOrgName(3).Text, "ORG_NAME_FROM")
         Call rpt.AddParam(mskOrg(4).Text, "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgName(4).Text, "ORG_NAME_TO")
         Call rpt.AddParam(sPeriod, "PERIOD")
'====================================================================================
      Case "ACCR210"
         
         sTmp = mCArray_cbo(cboDebtor.listindex + 1, COL_DEBTOR.C_CARD_ID)
         sTmp2 = mCArray_cbo(cboDebtor.listindex + 1, COL_DEBTOR.C_DEBTOR_ID)
         
         Set rpt = New clsRptACCR210
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(Trim$(txtYear210.Text), "BUDGET_YEAR")
         Call rpt.AddParam(Trim$(txtRecBgYear(4).Text), "JR_RCP_BG_YEAR")
         Call rpt.AddParam(sTmp, "CARD_ID")
         Call rpt.AddParam(mskOrg(7).Text, "ORG_CODE_FROM")
         Call rpt.AddParam(txtOrgName(7).Text, "ORG_NAME_FROM")
         Call rpt.AddParam(mskOrg(8).Text, "ORG_CODE_TO")
         Call rpt.AddParam(Trim$(txtPaySeqNoFrom.Text), "PAY_SEQ_NO_FROM")
         Call rpt.AddParam(Trim$(txtPaySeqNoTo.Text), "PAY_SEQ_NO_TO")
         If optPaySeq.value Then
            Call rpt.AddParam(optPaySeq.Caption, "DEBTOR_TYPE")
            Call rpt.AddParam("I", "FAT_TYPE")
            Call rpt.AddParam(sTmp2, "DEBTOR_ID")
         Else
            Call rpt.AddParam(optPayAll.Caption, "DEBTOR_TYPE")
            Call rpt.AddParam("P", "FAT_TYPE")
         End If
         Call rpt.AddParam(cboDebtor.Text, "DEBTOR_NAME")
'====================================================================================
      Case "ACCR211"
         
         Set rpt = New clsRptACCR211
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(Trim$(txtYear211.Text), "BUDGET_YEAR")
         Call rpt.AddParam(Trim$(txtRecBgYear(5).Text), "JR_RCP_BG_YEAR")
         Call rpt.AddParam(mskDate(4).Text, "DATE_FROM")
         Call rpt.AddParam(mskDate(7).Text, "DATE_TO")
         Call rpt.AddParam(mskOrg(5).Text, "ORG_CODE_FROM")
         Call rpt.AddParam(txtOrgName(5).Text, "ORG_NAME_FROM")
         Call rpt.AddParam(mskOrg(6).Text, "ORG_CODE_TO")
'====================================================================================
      Case "ACCR212"
          If cboType(3).listindex = 0 Then
            sRenterType = RENTER_TYPE_CODE_A
         ElseIf cboType(3).listindex = 1 Then
           sRenterType = RENTER_TYPE_CODE_B
         ElseIf cboType(3).listindex = 2 Then
            sRenterType = RENTER_TYPE_CODE_C
         ElseIf cboType(3).listindex = 3 Then
            sRenterType = RENTER_TYPE_CODE_D
         End If
         
         Set rpt = New clsRptACCR212
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear212.Text, "BUDGET_YEAR")
         Call rpt.AddParam(txtRenterCode(7).tag, "RENTER_ID")
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(mskOrg(9).Text, "ORG_CODE_FROM")
         Call rpt.AddParam(mskOrg(10).Text, "ORG_CODE_TO")
'====================================================================================
      Case "ACCR213"
         If cboType(4).listindex = 0 Then
            sRenterType = RENTER_TYPE_CODE_A
         ElseIf cboType(4).listindex = 1 Then
           sRenterType = RENTER_TYPE_CODE_B
         ElseIf cboType(4).listindex = 2 Then
            sRenterType = RENTER_TYPE_CODE_C
         ElseIf cboType(4).listindex = 3 Then
            sRenterType = RENTER_TYPE_CODE_D
         End If

         Set rpt = New clsRptACCR213
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear213.Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(11).tag, "RENT_ORG_ID")
         Call rpt.AddParam(mskOrg(11).Text, "RENT_ORG_CODE")
         Call rpt.AddParam(txtOrgName(11).Text, "RENT_ORG_NAME")
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(cboType(4).Text, "RENTER_TYPE_NAME")
         Call rpt.AddParam(txtRenterCode(8).tag, "RENTER_ID")
         Call rpt.AddParam(txtRenterCode(8).Text, "RENTER_CODE")
         Call rpt.AddParam(txtRenterName(8).Text, "RENTER_NAME")
         Call rpt.AddParam(mskDate(8).Text, "PURSUE_DATE_FR")
         Call rpt.AddParam(mskDate(9).Text, "PURSUE_DATE_TO")
'====================================================================================
   Case "ACCR214"
         Dim sBailType As String
         Dim sSTATUS As String
         
         Select Case cboBailType.listindex
            Case 0: sBailType = "EQ"
            Case 1: sBailType = "PT"
            Case 2: sBailType = "CE"
            Case 3: sBailType = "CB"
            Case 4: sBailType = "SV"
         End Select
         
         Select Case cboBailStatus.listindex
            Case 0: sSTATUS = "Y"
            Case 1: sSTATUS = "N"
            Case 2: sSTATUS = "A"
         End Select
                  
         Set rpt = New clsRptACCR214
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtBgYear214.Text, "BUDGET_YEAR")
         Call rpt.AddParam(Unformat_Org(mskOrg(12).Text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(25).Text), "ORG_CODE_TO")
         Call rpt.AddParam(sBailType, "BAIL_TYPE")
         Call rpt.AddParam(cboBailType.Text, "BAIL_TYPE_NAME")
         Call rpt.AddParam(txtBailDocNo.Text, "BAIL_DOC_NO")
         Call rpt.AddParam(sSTATUS, "STATUS")
         Call rpt.AddParam(cboBailStatus.Text, "STATUS_NAME")
         
         If mskDate(18).Text <> gConstMskDate Then
           Call rpt.AddParam(DateDMY2YMD(mskDate(18).Text), "RCP_DATE_FR")
           Call rpt.AddParam(mskDate(18).Text, "RCP_DATE_FR_TH")
           If mskDate(19).Text <> gConstMskDate Then
                Call rpt.AddParam(DateDMY2YMD(mskDate(19).Text), "RCP_DATE_TO")
                Call rpt.AddParam(mskDate(19).Text, "RCP_DATE_TO_TH")
           Else
                Call rpt.AddParam(DateDMY2YMD(mskDate(18).Text), "RCP_DATE_TO")
                Call rpt.AddParam(mskDate(18).Text, "RCP_DATE_TO_TH")
           End If
        Else
            Call rpt.AddParam("", "RCP_DATE_FR")
            Call rpt.AddParam("", "RCP_DATE_TO")
            Call rpt.AddParam("", "RCP_DATE_FR_TH")
            Call rpt.AddParam("", "RCP_DATE_TO_TH")
        End If
        
'====================================================================================
   Case "ACCR215", "ACCR216"
         If Not GetConditionString() Then GoTo BEFORE_EXIT
         Dim rentMonthType As String
        If cboRentMMType.Text = "ค่าเช่าประจำเดือนตามการใช้งาน" Then
           rentMonthType = "E"
        ElseIf cboRentMMType.Text = "ค่าเช่าประจำเดือนตามวันที่หนังสือ" Then
           rentMonthType = "A"
        Else
           rentMonthType = ""
        End If
         
       If (cboMonth(7).Text <> "") And (rentMonthType <> "A") Then
          Call GetIndexOfCboMonth(cboMonth(7), sMonthFrom)
          sMonthFrom = Format$(val(sMonthFrom), "00")
          sRentYyyyMmFr = Trim(txtRentYear(4).Text) & sMonthFrom
       Else
          sRentYyyyMmFr = ""
       End If
    
       If (cboMonth(8).Text <> "") And (rentMonthType <> "A") Then
          Call GetIndexOfCboMonth(cboMonth(8), sMonthTo)
          sMonthTo = Format$(val(sMonthTo), "00")
          sRentYyyyMmTo = Trim(txtRentYear(5).Text) & sMonthTo
       Else
          sRentYyyyMmTo = ""
       End If
         
         If mCurrentReport = "ACCR215" Then
            Set rpt = New clsRptACCR215
         ElseIf mCurrentReport = "ACCR216" Then
            Set rpt = New clsRptACCR216
        End If
        
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(sCondition, "CONDITION_STRING")
         Call rpt.AddParam(txtYear215.Text, "BUDGET_YEAR")
         Call rpt.AddParam(rentMonthType, "RENT_MONTH_TYPE")
         Call rpt.AddParam(sRentYyyyMmFr, "YEAR_MONTH_FR")
         Call rpt.AddParam(sRentYyyyMmTo, "YEAR_MONTH_TO")
         Call rpt.AddParam(GetRenterTypeCode(cboType(5).Text), "RENTER_TYPE")
         Call rpt.AddParam(txtRenterCode(9).Text, "RENTER_CODE_FR")
         Call rpt.AddParam(txtRenterCode(10).Text, "RENTER_CODE_TO")
     
        If mskOrg(13).Text <> gConstOrgFormat Then
            Call rpt.AddParam(Unformat_Org(mskOrg(13).Text), "ORG_CODE_FR")
            If mskOrg(14).Text <> gConstOrgFormat Then
                Call rpt.AddParam(Unformat_Org(mskOrg(14).Text), "ORG_CODE_TO")
            Else
                Call rpt.AddParam(Unformat_Org(mskOrg(13).Text), "ORG_CODE_TO")
            End If
        Else
            Call rpt.AddParam("", "ORG_CODE_FR")
            Call rpt.AddParam("", "ORG_CODE_TO")
        End If
        
        If mskDate(10).Text <> gConstMskDate Then
           Call rpt.AddParam(DateDMY2YMD(mskDate(10).Text), "RCP_DATE_FR")
           If mskDate(11).Text <> gConstMskDate Then
                Call rpt.AddParam(DateDMY2YMD(mskDate(11).Text), "RCP_DATE_TO")
           Else
                Call rpt.AddParam(DateDMY2YMD(mskDate(10).Text), "RCP_DATE_TO")
           End If
        Else
            Call rpt.AddParam("", "RCP_DATE_FR")
            Call rpt.AddParam("", "RCP_DATE_TO")
        End If
        
'        If (mskDate(16).Text <> gConstMskDate) And (rentMonthType = "A") Then
        If (mskDate(16).Text <> gConstMskDate) Then
           Call rpt.AddParam(DateDMY2YMD(mskDate(16).Text), "DOC_DATE_FR")
           If mskDate(17).Text <> gConstMskDate Then
                Call rpt.AddParam(DateDMY2YMD(mskDate(17).Text), "DOC_DATE_TO")
           Else
                Call rpt.AddParam(DateDMY2YMD(mskDate(16).Text), "DOC_DATE_TO")
           End If
        Else
            Call rpt.AddParam("", "DOC_DATE_FR")
            Call rpt.AddParam("", "DOC_DATE_TO")
        End If
        

'====================================================================================
   Case "ACCR217"
         Set rpt = New clsRptACCR217
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(Trim$(txtYear211.Text), "BUDGET_YEAR")
         Call rpt.AddParam(Trim$(txtRecBgYear(5).Text), "JR_RCP_BG_YEAR")
         Call rpt.AddParam(mskDate(4).Text, "DATE_FR")
         Call rpt.AddParam(mskDate(7).Text, "DATE_TO")
         Call rpt.AddParam(mskOrg(5).Text, "ORG_CODE_FR")
         Call rpt.AddParam(txtOrgName(5).Text, "ORG_NAME_FR")
         Call rpt.AddParam(mskOrg(6).Text, "ORG_CODE_TO")
'====================================================================================
   Case "ACCR219"
   
          Dim sBailType219 As String
          Dim sStatus219 As String
          Dim sCreditorId As String
          Dim sCreditorName As String
          
          Select Case cboBailType219.listindex
            Case 0: sBailType219 = ""
            Case 1: sBailType219 = "EQ"
            Case 2: sBailType219 = "PT"
            Case 3: sBailType219 = "CE"
            Case 4: sBailType219 = "CB"
            Case 5: sBailType219 = "SV"
            Case 6: sBailType219 = "AT"
         End Select
         
         Select Case cboStatus219.listindex
            Case 0: sStatus219 = ""
            Case 1: sStatus219 = "A"
            Case 2: sStatus219 = "B"
            Case 3: sStatus219 = "C"
         End Select
         
         Set rpt = New clsRptACCR219
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear219.Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(23).Text, "ORG_CODE_FR")
         Call rpt.AddParam(txtOrgName(23).Text, "ORG_NAME_FR")
         Call rpt.AddParam(mskOrg(24).Text, "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgName(24).Text, "ORG_NAME_TO")
         Call rpt.AddParam(mskDate(14).Text, "DATE_FR")
         Call rpt.AddParam(mskDate(15).Text, "DATE_TO")
         Call rpt.AddParam(sBailType219, "BAIL_TYPE")
         Call rpt.AddParam(cboBailType219.Text, "BAIL_TYPE_NAME")
         If cboCreditorName.listindex = -1 Then
            sCreditorId = ""
            sCreditorName = ""
         Else
            sCreditorId = mCreditor(cboCreditorName.listindex).id
            sCreditorName = mCreditor(cboCreditorName.listindex).name
         End If
         
         Call rpt.AddParam(sCreditorId, "CREDITOR_ID")
         Call rpt.AddParam(sCreditorName, "CREDITOR_NAME")
         Call rpt.AddParam(sStatus219, "STATUS")
         Call rpt.AddParam(cboStatus219.Text, "STATUS_NAME")
         
         '====================================================================================
      Case "ACCR222"
         
         Set rpt = New clsRptACCR225
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(Trim$(txtYear222.Text), "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(20).Text, "END_DATE")
         Call rpt.AddParam(mskOrg(26).Text, "ORG_CODE_FR")
         Call rpt.AddParam(txtOrgName(26).Text, "ORG_NAME_FR")
         Call rpt.AddParam(mskOrg(27).Text, "ORG_CODE_TO")
         Call rpt.AddParam(cboDataGroup.listindex, "DATA_GROUP")
         Call rpt.AddParam(cboDataGroup.Text, "DATA_GROUP_NAME")
         
   End Select
   
   ProcessReport = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

'==================================================
Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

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
   
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
  
  If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me)

   Call LoadReport
   Call InitData
   
   Call SetTreePermission("ACCS247", treeReport)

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmACCS247 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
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


Private Sub txtRenterCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtRenterCode(Index).tag = ""
   txtRenterName(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case Index
      Case 0, 1 'ACCR201
         If Not AccGetRenter(cboType(0), txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
   
      Case 2, 11 'ACCR202
         If Not AccGetRenter(cboType202, txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
   
      Case 3, 4 'ACCR205
         If Not AccGetRenter(cboType(1), txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
         
      Case 5, 6 'ACCR206
         If Not AccGetRenter(cboType(2), txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
   
      Case 7 'ACCR212
         If Not AccGetRenter(cboType(3), txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
   
      Case 8 'ACCR213
         If Not AccGetRenter(cboType(4), txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
         
      Case 9 'ACCR215,  ACCR216
         If Not AccGetRenter(cboType(5), txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
   
      Case 10 'ACCR215,  ACCR216
         If Not AccGetRenter(cboType(5), txtRenterCode(Index), txtRenterName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
   End Select
   
BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtRenterCode(Index).Visible And txtRenterCode(Index).Enabled Then
      txtRenterCode(Index).SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtYear201_Change()
On Error GoTo ErrHandle

   If Len(txtYear201.Text) <> 4 Then
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth(0).listindex > 0 And cboMonth(0).listindex < 4 Then
      txtYearFrom201.Text = val(txtYear201.Text) - 1
   ElseIf cboMonth(0).listindex > 3 Then
      txtYearFrom201.Text = txtYear201.Text
   End If
   
   If cboMonth(1).listindex > 0 And cboMonth(1).listindex < 4 Then
      txtYearTo201.Text = val(txtYear201.Text) - 1
   ElseIf cboMonth(1).listindex > 3 Then
      txtYearTo201.Text = txtYear201.Text
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear201_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear201_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear201)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear201_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear202_Click()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear202)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear202_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear203_Change(Index As Integer)
On Error GoTo ErrHandle

   If Index = 1 Then
      GoTo BEFORE_EXIT
   End If

   If Len(txtYear203(0).Text) <> 4 Then
      GoTo BEFORE_EXIT
   End If
      
   If cboMonth(2).listindex < 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboMonth(2).Text
      Case OCTOBER, NOVEMBER, DECEMBER
         txtYear203(1).Text = val(txtYear203(0).Text) - 1
      Case JANUARY, FEBRUARY, MARCH, APRIL, MAY, JUNE, JULY, AUGUST, SEPTEMBER
         txtYear203(1).Text = txtYear203(0).Text
      Case Else
         txtYear203(1).Text = ""
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear203_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear203_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear203(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear203_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear205_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear205)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear205_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtYearFrom201_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearFrom201)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearFrom201_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtYearTo201_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearTo201)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearTo201_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

