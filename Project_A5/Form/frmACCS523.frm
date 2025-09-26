VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS523 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9900
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   7095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdPreview 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   375
         Left            =   8460
         TabIndex        =   329
         Top             =   6480
         Width           =   1455
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   375
         Left            =   9960
         TabIndex        =   330
         Top             =   6480
         Width           =   1455
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   6015
         Left            =   5460
         TabIndex        =   3
         Top             =   150
         Width           =   6135
         Begin VB.Frame Frame5 
            BackColor       =   &H00C0FFFF&
            Caption         =   "เงื่อนไขการออกรายงาน"
            Height          =   5000
            Left            =   120
            TabIndex        =   6
            Top             =   860
            Width           =   5895
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0FFC0&
               Caption         =   "313"
               Height          =   735
               Index           =   15
               Left            =   1860
               TabIndex        =   278
               Top             =   3000
               Width           =   855
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   9
                  Left            =   5020
                  Style           =   1  'Graphical
                  TabIndex        =   290
                  Top             =   940
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   8
                  Left            =   3030
                  Style           =   1  'Graphical
                  TabIndex        =   287
                  Top             =   940
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   16
                  Left            =   1110
                  TabIndex        =   280
                  Top             =   210
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   12
                  Left            =   2160
                  TabIndex        =   284
                  TabStop         =   0   'False
                  Top             =   580
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Left            =   1785
                  TabIndex        =   283
                  Top             =   580
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   12
                  Left            =   1110
                  TabIndex        =   282
                  Top             =   580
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
                  Height          =   315
                  Index           =   8
                  Left            =   1920
                  TabIndex        =   286
                  Top             =   940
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
                  Index           =   9
                  Left            =   3900
                  TabIndex        =   289
                  Top             =   940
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
               Begin VB.Label Label50 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   3600
                  TabIndex        =   288
                  Top             =   1000
                  Width           =   180
               End
               Begin VB.Label Label49 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่รับเงินยืมทดรองจ่าย"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   150
                  TabIndex        =   285
                  Top             =   1000
                  Width           =   1725
               End
               Begin VB.Label Label23 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   165
                  TabIndex        =   279
                  Top             =   270
                  Width           =   870
               End
               Begin VB.Label Label19 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   345
                  TabIndex        =   281
                  Top             =   640
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               Caption         =   "538"
               Height          =   2295
               Index           =   24
               Left            =   120
               TabIndex        =   333
               Top             =   480
               Width           =   5700
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   17
                  Left            =   2280
                  Style           =   1  'Graphical
                  TabIndex        =   349
                  Top             =   1680
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   18
                  Left            =   4275
                  Style           =   1  'Graphical
                  TabIndex        =   348
                  Top             =   1680
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   28
                  Left            =   1860
                  TabIndex        =   344
                  Top             =   1320
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   27
                  Left            =   1860
                  TabIndex        =   340
                  Top             =   960
                  Width           =   375
               End
               Begin VB.CommandButton cmdAcc 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   1
                  Left            =   2010
                  TabIndex        =   337
                  Top             =   600
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   22
                  Left            =   1170
                  TabIndex        =   334
                  Top             =   240
                  Width           =   675
                  _ExtentX        =   1191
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
               Begin EMS.SmartTextBox txtAccName 
                  Height          =   315
                  Index           =   1
                  Left            =   2400
                  TabIndex        =   336
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   3135
                  _ExtentX        =   5530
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
               Begin EMS.SmartTextBox txtAccCode 
                  Height          =   315
                  Index           =   1
                  Left            =   1170
                  TabIndex        =   338
                  Top             =   600
                  Width           =   825
                  _ExtentX        =   1455
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   27
                  Left            =   2250
                  TabIndex        =   341
                  TabStop         =   0   'False
                  Top             =   960
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   27
                  Left            =   1170
                  TabIndex        =   342
                  Top             =   960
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
                  Index           =   28
                  Left            =   2250
                  TabIndex        =   345
                  TabStop         =   0   'False
                  Top             =   1320
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   28
                  Left            =   1170
                  TabIndex        =   346
                  Top             =   1320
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
                  Height          =   315
                  Index           =   17
                  Left            =   1170
                  TabIndex        =   350
                  Top             =   1680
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
                  Index           =   18
                  Left            =   3150
                  TabIndex        =   351
                  Top             =   1680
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
               Begin VB.Label lblDate538Fr 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่ลงบัญชี"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   353
                  Top             =   1740
                  Width           =   825
               End
               Begin VB.Label lblDate538To 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   2850
                  TabIndex        =   352
                  Top             =   1740
                  Width           =   180
               End
               Begin VB.Label lblOrg538To 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   930
                  TabIndex        =   347
                  Top             =   1380
                  Width           =   180
               End
               Begin VB.Label lblOrg538Fr 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   420
                  TabIndex        =   343
                  Top             =   1020
                  Width           =   690
               End
               Begin VB.Label Label74 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รหัสบัญชี"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   480
                  TabIndex        =   339
                  Top             =   660
                  Width           =   630
               End
               Begin VB.Label Label73 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   240
                  TabIndex        =   335
                  Top             =   300
                  Width           =   870
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0C0&
               Caption         =   "512"
               Height          =   735
               Index           =   9
               Left            =   930
               TabIndex        =   153
               Top             =   3060
               Width           =   855
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   7
                  Left            =   3435
                  Style           =   2  'Dropdown List
                  TabIndex        =   164
                  Top             =   990
                  Width           =   1665
               End
               Begin VB.CheckBox chkCloseBgFlag 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รวมยอดปิดบัญชีสิ้นปี"
                  Height          =   315
                  Index           =   1
                  Left            =   2190
                  TabIndex        =   156
                  Top             =   210
                  Width           =   1935
               End
               Begin EMS.SmartTextBox txtAccName 
                  Height          =   315
                  Index           =   0
                  Left            =   2340
                  TabIndex        =   168
                  TabStop         =   0   'False
                  Top             =   1380
                  Width           =   3135
                  _ExtentX        =   5530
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
               Begin VB.CommandButton cmdAcc 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   0
                  Left            =   1950
                  TabIndex        =   167
                  Top             =   1380
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtAccCode 
                  Height          =   315
                  Index           =   0
                  Left            =   1110
                  TabIndex        =   166
                  Top             =   1380
                  Width           =   825
                  _ExtentX        =   1455
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   4
                  Left            =   1110
                  Style           =   2  'Dropdown List
                  TabIndex        =   162
                  Top             =   990
                  Width           =   1665
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   10
                  Left            =   1110
                  TabIndex        =   155
                  Top             =   210
                  Width           =   555
                  _ExtentX        =   979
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   7
                  Left            =   1800
                  TabIndex        =   159
                  Top             =   600
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   7
                  Left            =   2190
                  TabIndex        =   160
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   7
                  Left            =   1110
                  TabIndex        =   158
                  Top             =   600
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label29 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3200
                  TabIndex        =   163
                  Top             =   1050
                  Width           =   180
               End
               Begin VB.Label Label48 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รหัสบัญชี"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   420
                  TabIndex        =   165
                  Top             =   1440
                  Width           =   630
               End
               Begin VB.Label Label47 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "งวดที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   675
                  TabIndex        =   161
                  Top             =   1050
                  Width           =   375
               End
               Begin VB.Label Label18 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   180
                  TabIndex        =   154
                  Top             =   270
                  Width           =   870
               End
               Begin VB.Label Label13 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   360
                  TabIndex        =   157
                  Top             =   660
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "501,02,04,05,06,07,13,27,28"
               ForeColor       =   &H00000000&
               Height          =   1095
               Index           =   0
               Left            =   90
               TabIndex        =   7
               Top             =   270
               Width           =   2295
               Begin VB.ComboBox cboGroup 
                  Height          =   315
                  Left            =   1320
                  Style           =   2  'Dropdown List
                  TabIndex        =   20
                  Top             =   1000
                  Width           =   1665
               End
               Begin VB.CheckBox chkCloseBgFlag 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รวมยอดปิดบัญชีสิ้นปี"
                  Height          =   315
                  Index           =   0
                  Left            =   2400
                  TabIndex        =   10
                  Top             =   300
                  Width           =   1935
               End
               Begin VB.ComboBox cboSrhFlag 
                  Height          =   315
                  Left            =   1320
                  TabIndex        =   26
                  Text            =   "cboSthFlag"
                  Top             =   1770
                  Width           =   3555
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   20
                  Left            =   2370
                  TabIndex        =   24
                  TabStop         =   0   'False
                  Top             =   1410
                  Width           =   3180
                  _ExtentX        =   5609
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
                  Left            =   1995
                  TabIndex        =   23
                  Top             =   1410
                  Width           =   375
               End
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   5
                  Left            =   3885
                  Style           =   2  'Dropdown List
                  TabIndex        =   14
                  Top             =   660
                  Width           =   1665
               End
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   0
                  Left            =   1320
                  Style           =   2  'Dropdown List
                  TabIndex        =   12
                  Top             =   660
                  Width           =   1665
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   0
                  Left            =   1320
                  TabIndex        =   9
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   0
                  Left            =   1320
                  TabIndex        =   16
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   0
                  Left            =   1995
                  TabIndex        =   17
                  Top             =   1050
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   0
                  Left            =   2370
                  TabIndex        =   18
                  TabStop         =   0   'False
                  Top             =   1050
                  Width           =   3180
                  _ExtentX        =   5609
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
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   20
                  Left            =   1320
                  TabIndex        =   22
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
               Begin VB.ComboBox cboBankType 
                  Height          =   315
                  Index           =   0
                  Left            =   1320
                  Style           =   2  'Dropdown List
                  TabIndex        =   355
                  Top             =   1410
                  Width           =   3555
               End
               Begin VB.Label lblGroup 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "กลุ่มหน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   250
                  TabIndex        =   19
                  Top             =   1070
                  Width           =   990
               End
               Begin VB.Label lblSthFlag 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "แสดงข้อมูลแบบ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   25
                  Top             =   1830
                  Width           =   1125
               End
               Begin VB.Label lblConOrgTo 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   420
                  TabIndex        =   21
                  Top             =   1500
                  Width           =   825
               End
               Begin VB.Label lblPeriod 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Index           =   1
                  Left            =   3630
                  TabIndex        =   13
                  Top             =   720
                  Width           =   180
               End
               Begin VB.Label Label28 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "งวดที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   870
                  TabIndex        =   11
                  Top             =   720
                  Width           =   375
               End
               Begin VB.Label Label25 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   375
                  TabIndex        =   8
                  Top             =   360
                  Width           =   870
               End
               Begin VB.Label lblConOrgFr 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   135
                  TabIndex        =   15
                  Top             =   1110
                  Width           =   1110
               End
               Begin VB.Label lblBankType 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทบัญชี"
                  Height          =   195
                  Index           =   0
                  Left            =   120
                  TabIndex        =   354
                  Top             =   1470
                  Width           =   1125
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0E0FF&
               Caption         =   "519"
               Height          =   735
               Index           =   8
               Left            =   3090
               TabIndex        =   253
               Top             =   3540
               Width           =   735
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   9
                  Left            =   1065
                  TabIndex        =   255
                  Top             =   315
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
               Begin VB.Label Label27 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   165
                  TabIndex        =   254
                  Top             =   375
                  Width           =   870
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "516,517,529"
               Height          =   735
               Index           =   6
               Left            =   90
               TabIndex        =   182
               Top             =   1380
               Width           =   1215
               Begin VB.CheckBox chkCloseBg 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รวมยอดปิดบัญชีสิ้นปี"
                  Height          =   255
                  Left            =   1920
                  TabIndex        =   185
                  Top             =   300
                  Width           =   1815
               End
               Begin VB.ComboBox cboReportType 
                  Height          =   315
                  Left            =   1020
                  Style           =   2  'Dropdown List
                  TabIndex        =   187
                  Top             =   660
                  Width           =   2415
               End
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   3
                  Left            =   1020
                  Style           =   2  'Dropdown List
                  TabIndex        =   193
                  Top             =   1440
                  Width           =   1815
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   5
                  Left            =   1710
                  TabIndex        =   190
                  Top             =   1050
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   7
                  Left            =   1020
                  TabIndex        =   184
                  Top             =   270
                  Width           =   600
                  _ExtentX        =   1058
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
                  Index           =   5
                  Left            =   2100
                  TabIndex        =   191
                  TabStop         =   0   'False
                  Top             =   1050
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   5
                  Left            =   1020
                  TabIndex        =   189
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
               Begin VB.Label Label22 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รูปแบบข้อมูล"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   75
                  LinkTimeout     =   70
                  TabIndex        =   186
                  Top             =   720
                  Width           =   900
               End
               Begin VB.Label Label21 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   105
                  TabIndex        =   183
                  Top             =   330
                  Width           =   870
               End
               Begin VB.Label Label20 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เดือน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   585
                  TabIndex        =   192
                  Top             =   1500
                  Width           =   390
               End
               Begin VB.Label lblOrg516 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   188
                  Top             =   1110
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0FFC0&
               Caption         =   "509,522"
               Height          =   735
               Index           =   3
               Left            =   1860
               TabIndex        =   300
               Top             =   2190
               Width           =   1020
               Begin VB.Frame fraACCR522 
                  BackColor       =   &H00C0FFFF&
                  BorderStyle     =   0  'None
                  Height          =   855
                  Left            =   70
                  TabIndex        =   313
                  Top             =   1920
                  Width           =   5550
                  Begin VB.CommandButton cmdOrg 
                     Caption         =   "..."
                     Height          =   320
                     Index           =   22
                     Left            =   2260
                     TabIndex        =   320
                     Top             =   437
                     Width           =   375
                  End
                  Begin VB.CommandButton cmdOrg 
                     Caption         =   "..."
                     Height          =   320
                     Index           =   21
                     Left            =   2260
                     TabIndex        =   316
                     Top             =   77
                     Width           =   375
                  End
                  Begin EMS.SmartTextBox txtOrgName 
                     Height          =   315
                     Index           =   21
                     Left            =   2655
                     TabIndex        =   317
                     TabStop         =   0   'False
                     Top             =   80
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
                  Begin EMS.SmartTextBox txtOrgName 
                     Height          =   315
                     Index           =   22
                     Left            =   2660
                     TabIndex        =   321
                     TabStop         =   0   'False
                     Top             =   440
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
                  Begin MSMask.MaskEdBox mskOrg 
                     Height          =   315
                     Index           =   21
                     Left            =   1560
                     TabIndex        =   315
                     Top             =   80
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
                     Left            =   1560
                     TabIndex        =   319
                     Top             =   440
                     Width           =   675
                     _ExtentX        =   1191
                     _ExtentY        =   556
                     _Version        =   393216
                     Appearance      =   0
                     MaxLength       =   6
                     Mask            =   "###-##"
                     PromptChar      =   "_"
                  End
                  Begin VB.Label lblOrgCodeFr 
                     Alignment       =   1  'Right Justify
                     BackStyle       =   0  'Transparent
                     Caption         =   "ศูนย์ต้นสังกัด(Pool)"
                     Height          =   195
                     Left            =   120
                     TabIndex        =   314
                     Top             =   140
                     Width           =   1335
                  End
                  Begin VB.Label lblOrgCodeTo 
                     Alignment       =   1  'Right Justify
                     BackStyle       =   0  'Transparent
                     Caption         =   "ถึง"
                     Height          =   195
                     Left            =   780
                     TabIndex        =   318
                     Top             =   500
                     Width           =   675
                  End
               End
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   6
                  Left            =   3375
                  Style           =   2  'Dropdown List
                  TabIndex        =   306
                  Top             =   690
                  Width           =   1785
               End
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   0
                  Left            =   2100
                  TabIndex        =   312
                  TabStop         =   0   'False
                  Top             =   1470
                  Width           =   3435
                  _ExtentX        =   6059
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
               Begin VB.CommandButton cmdRenter 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   0
                  Left            =   1710
                  TabIndex        =   311
                  Top             =   1470
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   0
                  Left            =   1065
                  TabIndex        =   310
                  Top             =   1470
                  Width           =   645
                  _ExtentX        =   1138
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
               Begin VB.ComboBox cboRenterType 
                  Height          =   315
                  Index           =   0
                  Left            =   1065
                  Style           =   2  'Dropdown List
                  TabIndex        =   308
                  Top             =   1080
                  Width           =   1875
               End
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   1
                  Left            =   1065
                  Style           =   2  'Dropdown List
                  TabIndex        =   304
                  Top             =   690
                  Width           =   1875
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   4
                  Left            =   1065
                  TabIndex        =   302
                  Top             =   315
                  Width           =   615
                  _ExtentX        =   1085
                  _ExtentY        =   556
                  Alignment       =   2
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
               Begin VB.Label lblPeriod 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   2
                  Left            =   3060
                  TabIndex        =   305
                  Top             =   750
                  Width           =   180
               End
               Begin VB.Label Label40 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "รหัสผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   360
                  TabIndex        =   309
                  Top             =   1530
                  Width           =   645
               End
               Begin VB.Label Label38 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   307
                  Top             =   1140
                  Width           =   915
               End
               Begin VB.Label lblYear 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   135
                  TabIndex        =   301
                  Top             =   375
                  Width           =   870
               End
               Begin VB.Label lblPeriod 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "งวดที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   0
                  Left            =   630
                  TabIndex        =   303
                  Top             =   750
                  Width           =   375
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0FFC0&
               Caption         =   "F225"
               Height          =   735
               Index           =   21
               Left            =   1860
               TabIndex        =   291
               Top             =   3870
               Width           =   735
               Begin VB.ComboBox cboEmployeeBail 
                  Height          =   315
                  Left            =   1530
                  TabIndex        =   299
                  Text            =   "Combo1"
                  Top             =   980
                  Width           =   4065
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   19
                  Left            =   2580
                  TabIndex        =   297
                  TabStop         =   0   'False
                  Top             =   600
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   19
                  Left            =   2205
                  TabIndex        =   296
                  Top             =   600
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   20
                  Left            =   1530
                  TabIndex        =   293
                  Top             =   240
                  Width           =   675
                  _ExtentX        =   1191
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
                  Index           =   19
                  Left            =   1530
                  TabIndex        =   295
                  Top             =   600
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label72 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชื่อลูกจ้าง"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   840
                  TabIndex        =   298
                  Top             =   1040
                  Width           =   645
               End
               Begin VB.Label Label71 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ลูกจ้างของหน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   294
                  Top             =   660
                  Width           =   1395
               End
               Begin VB.Label Label70 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   600
                  TabIndex        =   292
                  Top             =   300
                  Width           =   885
               End
            End
            Begin VB.Frame FrameCondition 
               Caption         =   "317, 318"
               Height          =   735
               Index           =   14
               Left            =   2685
               TabIndex        =   267
               Top             =   1350
               Width           =   975
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   14
                  Left            =   4140
                  Style           =   1  'Graphical
                  TabIndex        =   277
                  Top             =   930
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   7
                  Left            =   2190
                  Style           =   1  'Graphical
                  TabIndex        =   274
                  Top             =   930
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   15
                  Left            =   1050
                  TabIndex        =   271
                  Top             =   570
                  Width           =   735
                  _ExtentX        =   1296
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   11
                  Left            =   2100
                  TabIndex        =   332
                  TabStop         =   0   'False
                  Top             =   210
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   11
                  Left            =   1725
                  TabIndex        =   331
                  Top             =   210
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   11
                  Left            =   1050
                  TabIndex        =   269
                  Top             =   210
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
                  Index           =   7
                  Left            =   1050
                  TabIndex        =   273
                  Top             =   930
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
                  Index           =   14
                  Left            =   3000
                  TabIndex        =   276
                  Top             =   930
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
               Begin VB.Label lblPayDate 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   2715
                  TabIndex        =   275
                  Top             =   990
                  Width           =   180
               End
               Begin VB.Label lbDateName 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่จ่ายเงิน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   105
                  TabIndex        =   272
                  Top             =   990
                  Width           =   855
               End
               Begin VB.Label Label14 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   270
                  Top             =   630
                  Width           =   870
               End
               Begin VB.Label Label12 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   270
                  TabIndex        =   268
                  Top             =   270
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0E0FF&
               Caption         =   "F224"
               Height          =   735
               Index           =   20
               Left            =   975
               TabIndex        =   256
               Top             =   3870
               Width           =   735
               Begin EMS.ComboSelect cboCreditior 
                  Height          =   315
                  Left            =   1590
                  TabIndex        =   264
                  Top             =   915
                  Width           =   4005
                  _ExtentX        =   7064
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
               Begin VB.ComboBox cboBailType 
                  Height          =   315
                  Left            =   1590
                  TabIndex        =   266
                  Text            =   "Combo1"
                  Top             =   1290
                  Width           =   4005
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   18
                  Left            =   2670
                  TabIndex        =   262
                  TabStop         =   0   'False
                  Top             =   560
                  Width           =   2900
                  _ExtentX        =   5106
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
                  Index           =   18
                  Left            =   2295
                  TabIndex        =   261
                  Top             =   560
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   19
                  Left            =   1590
                  TabIndex        =   258
                  Top             =   180
                  Width           =   735
                  _ExtentX        =   1296
                  _ExtentY        =   556
                  Alignment       =   2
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
                  Index           =   18
                  Left            =   1590
                  TabIndex        =   260
                  Top             =   560
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label69 
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทเงินประกัน"
                  Height          =   195
                  Left            =   150
                  TabIndex        =   265
                  Top             =   1350
                  Width           =   1335
               End
               Begin VB.Label Label68 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชื่อลูกหนี้"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   840
                  TabIndex        =   263
                  Top             =   975
                  Width           =   645
               End
               Begin VB.Label Label67 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "เจ้าหนี้ของหน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   259
                  Top             =   615
                  Width           =   1425
               End
               Begin VB.Label Label66 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   600
                  TabIndex        =   257
                  Top             =   240
                  Width           =   885
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0E0FF&
               Caption         =   "314"
               Height          =   735
               Index           =   19
               Left            =   975
               TabIndex        =   245
               Top             =   2190
               Width           =   735
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   12
                  Left            =   2490
                  Style           =   1  'Graphical
                  TabIndex        =   252
                  Top             =   660
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   17
                  Left            =   2460
                  TabIndex        =   249
                  TabStop         =   0   'False
                  Top             =   270
                  Width           =   3195
                  _ExtentX        =   5636
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   4210752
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
                  Index           =   17
                  Left            =   2070
                  TabIndex        =   248
                  Top             =   270
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   17
                  Left            =   1380
                  TabIndex        =   247
                  Top             =   270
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
                  TabIndex        =   251
                  Top             =   660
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
               Begin VB.Label Label65 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่ตรวจนับเงิน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   250
                  Top             =   713
                  Width           =   1215
               End
               Begin VB.Label Label64 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   570
                  TabIndex        =   246
                  Top             =   270
                  Width           =   735
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "R316"
               Height          =   735
               Index           =   13
               Left            =   90
               TabIndex        =   230
               Tag             =   "ACCSR316"
               Top             =   3870
               Width           =   735
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   13
                  Left            =   4125
                  Style           =   1  'Graphical
                  TabIndex        =   242
                  Top             =   990
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtNoReq 
                  Height          =   315
                  Left            =   1200
                  TabIndex        =   244
                  Top             =   1350
                  Width           =   2085
                  _ExtentX        =   3678
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   6
                  Left            =   2310
                  Style           =   1  'Graphical
                  TabIndex        =   239
                  Top             =   990
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   14
                  Left            =   1200
                  TabIndex        =   236
                  Top             =   630
                  Width           =   705
                  _ExtentX        =   1244
                  _ExtentY        =   556
                  Alignment       =   2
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   10
                  Left            =   2250
                  TabIndex        =   234
                  TabStop         =   0   'False
                  Top             =   270
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   10
                  Left            =   1875
                  TabIndex        =   233
                  Top             =   270
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   10
                  Left            =   1200
                  TabIndex        =   232
                  Top             =   270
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
                  Height          =   315
                  Index           =   6
                  Left            =   1200
                  TabIndex        =   238
                  Top             =   990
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
                  Index           =   13
                  Left            =   3015
                  TabIndex        =   241
                  Top             =   990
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
               Begin VB.ComboBox cboBankType 
                  Height          =   315
                  Index           =   2
                  Left            =   1200
                  Style           =   2  'Dropdown List
                  TabIndex        =   358
                  Top             =   1710
                  Width           =   3315
               End
               Begin VB.Label lblDate 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   1
                  Left            =   2760
                  TabIndex        =   240
                  Top             =   1043
                  Width           =   180
               End
               Begin VB.Label Label11 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เลขที่ใบนำฝาก"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   75
                  TabIndex        =   243
                  Top             =   1410
                  Width           =   1035
               End
               Begin VB.Label Label10 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่นำฝาก"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   0
                  Left            =   315
                  TabIndex        =   237
                  Top             =   1043
                  Width           =   795
               End
               Begin VB.Label Label9 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   240
                  TabIndex        =   235
                  Top             =   690
                  Width           =   870
               End
               Begin VB.Label Label8 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   420
                  TabIndex        =   231
                  Top             =   330
                  Width           =   690
               End
               Begin VB.Label lblBankType 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทบัญชี"
                  Height          =   195
                  Index           =   2
                  Left            =   0
                  TabIndex        =   359
                  Top             =   1770
                  Width           =   1125
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0E0FF&
               Caption         =   "518, E520"
               Height          =   735
               Index           =   7
               Left            =   1335
               TabIndex        =   222
               Top             =   1380
               Width           =   1080
               Begin VB.CheckBox chkCloseBgFlag 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "รวมยอดปิดบัญชีสิ้นปี"
                  Height          =   315
                  Index           =   2
                  Left            =   2040
                  TabIndex        =   225
                  Top             =   290
                  Width           =   1935
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   6
                  Left            =   1680
                  TabIndex        =   228
                  Top             =   690
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   8
                  Left            =   990
                  TabIndex        =   224
                  Top             =   300
                  Width           =   600
                  _ExtentX        =   1058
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
                  Index           =   6
                  Left            =   2070
                  TabIndex        =   229
                  TabStop         =   0   'False
                  Top             =   690
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   6
                  Left            =   990
                  TabIndex        =   227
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
               Begin VB.Label Label26 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   240
                  TabIndex        =   226
                  Top             =   750
                  Width           =   690
               End
               Begin VB.Label Label24 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   75
                  TabIndex        =   223
                  Top             =   360
                  Width           =   855
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "321"
               Height          =   735
               Index           =   18
               Left            =   90
               TabIndex        =   211
               Top             =   3000
               Width           =   735
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   11
                  Left            =   2610
                  Style           =   1  'Graphical
                  TabIndex        =   221
                  Top             =   990
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   10
                  Left            =   2610
                  Style           =   1  'Graphical
                  TabIndex        =   218
                  Top             =   640
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   16
                  Left            =   2580
                  TabIndex        =   215
                  TabStop         =   0   'False
                  Top             =   270
                  Width           =   3060
                  _ExtentX        =   5398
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
                  Index           =   16
                  Left            =   2190
                  TabIndex        =   214
                  Top             =   270
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   16
                  Left            =   1500
                  TabIndex        =   213
                  Top             =   270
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
                  Index           =   10
                  Left            =   1500
                  TabIndex        =   217
                  Top             =   645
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
                  Left            =   1500
                  TabIndex        =   220
                  Top             =   990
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
               Begin VB.Label Label63 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   990
                  TabIndex        =   219
                  Top             =   990
                  Width           =   435
               End
               Begin VB.Label Label62 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่บันทึกรายการ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   150
                  TabIndex        =   216
                  Top             =   645
                  Width           =   1275
               End
               Begin VB.Label Label61 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   690
                  TabIndex        =   212
                  Top             =   330
                  Width           =   735
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00C0C0FF&
               Caption         =   "R309"
               Height          =   735
               Index           =   12
               Left            =   90
               TabIndex        =   194
               Top             =   2190
               Width           =   735
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   5
                  Left            =   4560
                  Style           =   1  'Graphical
                  TabIndex        =   210
                  Top             =   1320
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   4
                  Left            =   2340
                  Style           =   1  'Graphical
                  TabIndex        =   207
                  Top             =   1320
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtChNoTo 
                  Height          =   315
                  Left            =   3420
                  TabIndex        =   204
                  Top             =   960
                  Width           =   1515
                  _ExtentX        =   2672
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
                  InputStyle      =   1
                  MaxValue        =   9999999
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
               Begin EMS.SmartTextBox txtChNoFrom 
                  Height          =   315
                  Left            =   1200
                  TabIndex        =   202
                  Top             =   960
                  Width           =   1515
                  _ExtentX        =   2672
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   1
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
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   13
                  Left            =   1200
                  TabIndex        =   200
                  Top             =   600
                  Width           =   705
                  _ExtentX        =   1244
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   9
                  Left            =   2250
                  TabIndex        =   198
                  TabStop         =   0   'False
                  Top             =   240
                  Width           =   3300
                  _ExtentX        =   5821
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
                  Index           =   9
                  Left            =   1875
                  TabIndex        =   197
                  Top             =   240
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   9
                  Left            =   1200
                  TabIndex        =   196
                  Top             =   240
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
                  Index           =   4
                  Left            =   1200
                  TabIndex        =   206
                  Top             =   1320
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
                  Index           =   5
                  Left            =   3420
                  TabIndex        =   209
                  Top             =   1320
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
               Begin VB.ComboBox cboBankType 
                  Height          =   315
                  Index           =   1
                  Left            =   1200
                  Style           =   2  'Dropdown List
                  TabIndex        =   357
                  Top             =   1650
                  Width           =   3735
               End
               Begin VB.Label Label7 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   3120
                  TabIndex        =   208
                  Top             =   1365
                  Width           =   180
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่สั่งจ่ายเช็ค"
                  Height          =   195
                  Left            =   90
                  TabIndex        =   205
                  Top             =   1373
                  Width           =   1035
               End
               Begin VB.Label Label5 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  Height          =   195
                  Left            =   3150
                  TabIndex        =   203
                  Top             =   1020
                  Width           =   180
               End
               Begin VB.Label Label4 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เลขที่เช็ค "
                  Height          =   195
                  Left            =   450
                  TabIndex        =   201
                  Top             =   1020
                  Width           =   690
               End
               Begin VB.Label lbBgYear 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   199
                  Top             =   660
                  Width           =   870
               End
               Begin VB.Label Label3 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   450
                  TabIndex        =   195
                  Top             =   240
                  Width           =   690
               End
               Begin VB.Label lblBankType 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทบัญชี"
                  Height          =   195
                  Index           =   1
                  Left            =   0
                  TabIndex        =   356
                  Top             =   1710
                  Width           =   1125
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0FF&
               Caption         =   "R503"
               Height          =   735
               Index           =   1
               Left            =   4860
               TabIndex        =   169
               Top             =   3540
               Width           =   735
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   1
                  Left            =   1050
                  TabIndex        =   171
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
               Begin VB.ComboBox cboMonth 
                  Height          =   315
                  Index           =   0
                  Left            =   1035
                  Style           =   2  'Dropdown List
                  TabIndex        =   179
                  Top             =   1500
                  Width           =   1455
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   2
                  Left            =   2790
                  TabIndex        =   181
                  TabStop         =   0   'False
                  Top             =   1500
                  Width           =   585
                  _ExtentX        =   1032
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin VB.ComboBox cboBookBank 
                  Height          =   315
                  Index           =   0
                  Left            =   1035
                  Style           =   2  'Dropdown List
                  TabIndex        =   177
                  Top             =   1110
                  Width           =   4425
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   1
                  Left            =   1740
                  TabIndex        =   174
                  Top             =   717
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   1
                  Left            =   1050
                  TabIndex        =   173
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   1
                  Left            =   2130
                  TabIndex        =   175
                  TabStop         =   0   'False
                  Top             =   720
                  Width           =   3300
                  _ExtentX        =   5821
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
               Begin VB.Label Label30 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   170
                  Top             =   360
                  Width           =   870
               End
               Begin VB.Label lblMonthYear_2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "/"
                  Height          =   195
                  Left            =   2580
                  TabIndex        =   180
                  Top             =   1560
                  Width           =   75
               End
               Begin VB.Label lblMonthYear_1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เดือน / ปี "
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   178
                  Top             =   1560
                  Width           =   705
               End
               Begin VB.Label lblBank 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "บัญชีธนาคาร"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   176
                  Top             =   1170
                  Width           =   900
               End
               Begin VB.Label Label1 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   172
                  Top             =   780
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0C0&
               Caption         =   "R222"
               Height          =   735
               Index           =   23
               Left            =   3930
               TabIndex        =   137
               Top             =   2740
               Width           =   735
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   16
                  Left            =   4350
                  Style           =   1  'Graphical
                  TabIndex        =   142
                  Top             =   270
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   26
                  Left            =   1770
                  TabIndex        =   149
                  Top             =   990
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   25
                  Left            =   1770
                  TabIndex        =   145
                  Top             =   630
                  Width           =   375
               End
               Begin VB.ComboBox cboDataGroup 
                  Height          =   315
                  Left            =   1065
                  Style           =   2  'Dropdown List
                  TabIndex        =   152
                  Top             =   1350
                  Width           =   2220
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   26
                  Left            =   2160
                  TabIndex        =   150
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
                  Index           =   25
                  Left            =   2160
                  TabIndex        =   146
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
                  TabIndex        =   139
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
                  Index           =   16
                  Left            =   3225
                  TabIndex        =   141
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
                  Index           =   25
                  Left            =   1065
                  TabIndex        =   144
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
                  Index           =   26
                  Left            =   1065
                  TabIndex        =   148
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
               Begin VB.Label lblDate222 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "สิ้นสุด ณ วันที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   2205
                  TabIndex        =   140
                  Top             =   330
                  Width           =   945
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
                  TabIndex        =   147
                  Top             =   1050
                  Width           =   180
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
                  TabIndex        =   138
                  Top             =   330
                  Width           =   870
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
                  TabIndex        =   143
                  Top             =   690
                  Width           =   690
               End
               Begin VB.Label lblDataGroup 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภท"
                  Height          =   195
                  Index           =   2
                  Left            =   435
                  TabIndex        =   151
                  Top             =   1410
                  Width           =   555
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0FF&
               Caption         =   "131"
               Height          =   735
               Index           =   22
               Left            =   4860
               TabIndex        =   121
               Top             =   2740
               Width           =   735
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   315
                  Index           =   24
                  Left            =   2000
                  TabIndex        =   135
                  Top             =   1380
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   315
                  Index           =   23
                  Left            =   2000
                  TabIndex        =   131
                  Top             =   1020
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   315
                  Index           =   15
                  Left            =   4455
                  Style           =   1  'Graphical
                  TabIndex        =   126
                  Top             =   300
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   23
                  Left            =   2400
                  TabIndex        =   132
                  Top             =   1020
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
                  Index           =   23
                  Left            =   1260
                  TabIndex        =   130
                  Top             =   1020
                  Width           =   720
                  _ExtentX        =   1270
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   21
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   24
                  Left            =   2400
                  TabIndex        =   136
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
                  Index           =   24
                  Left            =   1260
                  TabIndex        =   134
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   315
                  Index           =   15
                  Left            =   3300
                  TabIndex        =   125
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
               Begin EMS.ComboSelect cboExpName 
                  Height          =   315
                  Left            =   1260
                  TabIndex        =   128
                  Top             =   660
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
               Begin VB.Label Label79 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   122
                  Top             =   360
                  Width           =   870
               End
               Begin VB.Label Label78 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00400000&
                  Height          =   195
                  Left            =   465
                  TabIndex        =   129
                  Top             =   1080
                  Width           =   690
               End
               Begin VB.Label Label77 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   975
                  TabIndex        =   133
                  Top             =   1440
                  Width           =   180
               End
               Begin VB.Label Label76 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าใช้จ่าย"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   510
                  TabIndex        =   127
                  Top             =   720
                  Width           =   645
               End
               Begin VB.Label Label75 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00C0FFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "สิ้นสุด ณ วันที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   2250
                  TabIndex        =   124
                  Top             =   360
                  Width           =   945
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0FF&
               Caption         =   "319"
               Height          =   735
               Index           =   17
               Left            =   4860
               TabIndex        =   108
               Top             =   1950
               Width           =   735
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   18
                  Left            =   1740
                  TabIndex        =   110
                  Top             =   240
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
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
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   15
                  Left            =   2820
                  TabIndex        =   114
                  TabStop         =   0   'False
                  Top             =   615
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
                  Index           =   15
                  Left            =   2437
                  TabIndex        =   113
                  Top             =   610
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskOrg 
                  Height          =   315
                  Index           =   15
                  Left            =   1740
                  TabIndex        =   112
                  Top             =   615
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox txtCardIdAccr320 
                  Height          =   315
                  Left            =   1740
                  TabIndex        =   118
                  Top             =   1380
                  Width           =   1725
                  _ExtentX        =   3043
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   17
                  Mask            =   "#-####-#####-##-#"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDocNoAccr320 
                  Height          =   315
                  Left            =   1740
                  TabIndex        =   120
                  Top             =   1760
                  Width           =   1725
                  _ExtentX        =   3043
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   15
                  Mask            =   "บย.###/####/###"
                  PromptChar      =   "_"
               End
               Begin EMS.ComboSelect cboBorrowName 
                  Height          =   315
                  Left            =   1740
                  TabIndex        =   116
                  Top             =   990
                  Width           =   3705
                  _ExtentX        =   6535
                  _ExtentY        =   556
                  LockLevel       =   1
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
               Begin VB.Label Label60 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เลขที่สัญญาการยืมเงิน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   120
                  TabIndex        =   119
                  Top             =   1820
                  Width           =   1545
               End
               Begin VB.Label Label59 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "เลขประจำตัวประชาชน"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   117
                  Top             =   1440
                  Width           =   1575
               End
               Begin VB.Label Label58 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชื่อผู้ยืม"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   1140
                  TabIndex        =   115
                  Top             =   1050
                  Width           =   525
               End
               Begin VB.Label Label57 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   930
                  TabIndex        =   111
                  Top             =   675
                  Width           =   735
               End
               Begin VB.Label Label56 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   750
                  TabIndex        =   109
                  Top             =   300
                  Width           =   915
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0C0&
               Caption         =   "212"
               Height          =   735
               Index           =   16
               Left            =   3930
               TabIndex        =   91
               Top             =   1950
               Width           =   735
               Begin EMS.SmartTextBox txtRenterName 
                  Height          =   315
                  Index           =   1
                  Left            =   2550
                  TabIndex        =   107
                  TabStop         =   0   'False
                  Top             =   1770
                  Width           =   3000
                  _ExtentX        =   5292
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
               Begin EMS.SmartTextBox txtRenterCode 
                  Height          =   315
                  Index           =   1
                  Left            =   1500
                  TabIndex        =   105
                  Top             =   1770
                  Width           =   705
                  _ExtentX        =   1244
                  _ExtentY        =   556
                  Alignment       =   2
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
               Begin VB.CommandButton cmdRenter 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   1
                  Left            =   2160
                  TabIndex        =   106
                  Top             =   1770
                  Width           =   375
               End
               Begin VB.ComboBox cboRenterType 
                  Height          =   315
                  Index           =   1
                  Left            =   1500
                  Style           =   2  'Dropdown List
                  TabIndex        =   103
                  Top             =   1380
                  Width           =   1875
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   14
                  Left            =   2580
                  TabIndex        =   101
                  TabStop         =   0   'False
                  Top             =   1020
                  Width           =   3000
                  _ExtentX        =   5292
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
                  Index           =   14
                  Left            =   2190
                  TabIndex        =   100
                  Top             =   1020
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   13
                  Left            =   2580
                  TabIndex        =   97
                  TabStop         =   0   'False
                  Top             =   640
                  Width           =   3000
                  _ExtentX        =   5292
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
                  Index           =   13
                  Left            =   2190
                  TabIndex        =   96
                  Top             =   640
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   17
                  Left            =   1500
                  TabIndex        =   93
                  Top             =   270
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  Alignment       =   2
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
                  Index           =   13
                  Left            =   1500
                  TabIndex        =   95
                  Top             =   640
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
                  TabIndex        =   99
                  Top             =   1020
                  Width           =   675
                  _ExtentX        =   1191
                  _ExtentY        =   556
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   6
                  Mask            =   "###-##"
                  PromptChar      =   "_"
               End
               Begin VB.Label Label55 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "รหัสผู้เช่า"
                  Height          =   195
                  Left            =   720
                  TabIndex        =   104
                  Top             =   1830
                  Width           =   735
               End
               Begin VB.Label Label54 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผู้เช่า"
                  Height          =   195
                  Left            =   540
                  TabIndex        =   102
                  Top             =   1440
                  Width           =   915
               End
               Begin VB.Label Label53 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง หน่วยงาน"
                  Height          =   195
                  Left            =   540
                  TabIndex        =   98
                  Top             =   1080
                  Width           =   915
               End
               Begin VB.Label Label52 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ลูกหนี้ของหน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   94
                  Top             =   700
                  Width           =   1395
               End
               Begin VB.Label Label51 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   570
                  TabIndex        =   92
                  Top             =   330
                  Width           =   885
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0FF&
               Caption         =   "520 - 525"
               Height          =   825
               Index           =   11
               Left            =   4860
               TabIndex        =   81
               Top             =   1020
               Width           =   885
               Begin EMS.SmartTextBox txtReportName 
                  Height          =   315
                  Left            =   2430
                  TabIndex        =   87
                  TabStop         =   0   'False
                  Top             =   690
                  Width           =   3100
                  _ExtentX        =   5477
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
               Begin EMS.SmartTextBox txtReportCode 
                  Height          =   315
                  Left            =   1230
                  TabIndex        =   85
                  Top             =   690
                  Width           =   795
                  _ExtentX        =   1402
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   16777215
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
               Begin VB.CommandButton cmdReport 
                  Caption         =   "..."
                  Height          =   320
                  Left            =   2040
                  TabIndex        =   86
                  Top             =   690
                  Width           =   375
               End
               Begin VB.OptionButton OptBefore 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ผลรวมงบก่อนการปรับปรุง"
                  Height          =   315
                  Left            =   1230
                  TabIndex        =   90
                  Top             =   1440
                  Width           =   2415
               End
               Begin VB.OptionButton OptAfter 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "ผลรวมงบหลังการปรับปรุง"
                  Height          =   315
                  Left            =   1230
                  TabIndex        =   89
                  Top             =   1110
                  Width           =   2445
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   12
                  Left            =   1230
                  TabIndex        =   83
                  Top             =   270
                  Width           =   615
                  _ExtentX        =   1085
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
               Begin VB.Label lblReportCode 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทรายงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   75
                  TabIndex        =   84
                  Top             =   690
                  Width           =   1095
               End
               Begin VB.Label Label2 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประเภทผลรวม"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   135
                  TabIndex        =   88
                  Top             =   1140
                  Width           =   1035
               End
               Begin VB.Label Label32 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   82
                  Top             =   270
                  Width           =   870
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0C0&
               Caption         =   "514,526"
               Height          =   855
               Index           =   10
               Left            =   3930
               TabIndex        =   70
               Top             =   1020
               Width           =   855
               Begin VB.CommandButton cmdSupplier 
                  Caption         =   "..."
                  Height          =   320
                  Left            =   1710
                  TabIndex        =   79
                  Top             =   1080
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   8
                  Left            =   1710
                  TabIndex        =   75
                  Top             =   690
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   11
                  Left            =   1020
                  TabIndex        =   72
                  Top             =   300
                  Width           =   600
                  _ExtentX        =   1058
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
                  Index           =   8
                  Left            =   2100
                  TabIndex        =   76
                  TabStop         =   0   'False
                  Top             =   690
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
               Begin EMS.SmartTextBox txtSupplierCode 
                  Height          =   315
                  Left            =   1020
                  TabIndex        =   78
                  Top             =   1080
                  Width           =   675
                  _ExtentX        =   1191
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
               Begin EMS.SmartTextBox txtSupplierName 
                  Height          =   315
                  Left            =   2100
                  TabIndex        =   80
                  TabStop         =   0   'False
                  Top             =   1080
                  Width           =   3465
                  _ExtentX        =   6112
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
                  Index           =   8
                  Left            =   1020
                  TabIndex        =   74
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
               Begin VB.Label Label17 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   270
                  TabIndex        =   73
                  Top             =   750
                  Width           =   690
               End
               Begin VB.Label Label16 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผู้ขาย"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   585
                  TabIndex        =   77
                  Top             =   1140
                  Width           =   375
               End
               Begin VB.Label Label15 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   90
                  TabIndex        =   71
                  Top             =   360
                  Width           =   870
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0FF&
               Caption         =   "511"
               Height          =   705
               Index           =   5
               Left            =   4740
               TabIndex        =   55
               Top             =   240
               Width           =   750
               Begin VB.ComboBox cboRefDocType 
                  Height          =   315
                  Left            =   1260
                  TabIndex        =   69
                  Text            =   "cboRefDocType"
                  Top             =   1470
                  Width           =   4065
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   4
                  Left            =   2340
                  TabIndex        =   61
                  TabStop         =   0   'False
                  Top             =   720
                  Width           =   3270
                  _ExtentX        =   5768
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
                  Index           =   4
                  Left            =   1950
                  TabIndex        =   60
                  Top             =   720
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   6
                  Left            =   1260
                  TabIndex        =   57
                  Top             =   330
                  Width           =   555
                  _ExtentX        =   979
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
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   3
                  Left            =   4470
                  Style           =   1  'Graphical
                  TabIndex        =   67
                  Top             =   1110
                  Width           =   375
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   2
                  Left            =   2370
                  Style           =   1  'Graphical
                  TabIndex        =   64
                  Top             =   1110
                  Width           =   375
               End
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   2
                  Left            =   1260
                  TabIndex        =   63
                  Top             =   1110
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
                  Index           =   3
                  Left            =   3360
                  TabIndex        =   66
                  Top             =   1110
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
                  Index           =   4
                  Left            =   1260
                  TabIndex        =   59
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
               Begin VB.Label Label42 
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผ่านข้อมูลมาจาก"
                  Height          =   195
                  Left            =   75
                  TabIndex        =   68
                  Top             =   1530
                  Width           =   1125
               End
               Begin VB.Label Label46 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3120
                  TabIndex        =   65
                  Top             =   1170
                  Width           =   180
               End
               Begin VB.Label Label45 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่บันทึก"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   450
                  TabIndex        =   62
                  Top             =   1170
                  Width           =   750
               End
               Begin VB.Label Label39 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   510
                  TabIndex        =   58
                  Top             =   780
                  Width           =   690
               End
               Begin VB.Label Label37 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   330
                  TabIndex        =   56
                  Top             =   390
                  Width           =   870
               End
            End
            Begin VB.Frame FrameCondition 
               BackColor       =   &H00FFC0C0&
               Caption         =   "510"
               Height          =   735
               Index           =   4
               Left            =   3930
               TabIndex        =   42
               Top             =   240
               Width           =   735
               Begin EMS.SmartTextBox txtJournalNo 
                  Height          =   315
                  Left            =   1200
                  TabIndex        =   54
                  Top             =   1470
                  Width           =   2385
                  _ExtentX        =   4207
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin VB.ComboBox cboPassFrom 
                  Height          =   315
                  Left            =   1200
                  Style           =   2  'Dropdown List
                  TabIndex        =   52
                  Top             =   1080
                  Width           =   855
               End
               Begin VB.ComboBox cboPeriod 
                  Height          =   315
                  Index           =   2
                  Left            =   2760
                  Style           =   2  'Dropdown List
                  TabIndex        =   46
                  Top             =   300
                  Width           =   1785
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   5
                  Left            =   1200
                  TabIndex        =   44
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
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   3
                  Left            =   1890
                  TabIndex        =   49
                  Top             =   690
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   3
                  Left            =   2300
                  TabIndex        =   50
                  TabStop         =   0   'False
                  Top             =   690
                  Width           =   3105
                  _ExtentX        =   5477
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
                  Index           =   3
                  Left            =   1200
                  TabIndex        =   48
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
               Begin VB.Label Label44 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "อ้างถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   750
                  TabIndex        =   53
                  Top             =   1530
                  Width           =   420
               End
               Begin VB.Label Label43 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ผ่านรายการจาก"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   51
                  Top             =   1140
                  Width           =   1110
               End
               Begin VB.Label lblPeriod 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "งวดที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Index           =   4
                  Left            =   2310
                  TabIndex        =   45
                  Top             =   360
                  Width           =   375
               End
               Begin VB.Label Label41 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   300
                  TabIndex        =   43
                  Top             =   360
                  Width           =   870
               End
               Begin VB.Label Label36 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   480
                  TabIndex        =   47
                  Top             =   750
                  Width           =   690
               End
            End
            Begin VB.Frame FrameCondition 
               Caption         =   "508, 515,125"
               ForeColor       =   &H00FF0000&
               Height          =   1065
               Index           =   2
               Left            =   2415
               TabIndex        =   27
               Top             =   270
               Width           =   1245
               Begin VB.ComboBox cboReqStatus 
                  Height          =   315
                  Left            =   1470
                  TabIndex        =   41
                  Text            =   "cboReqStatus"
                  Top             =   1350
                  Width           =   2265
               End
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   1
                  Left            =   4440
                  Style           =   1  'Graphical
                  TabIndex        =   39
                  Top             =   990
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtYear 
                  Height          =   315
                  Index           =   3
                  Left            =   1470
                  TabIndex        =   29
                  Top             =   210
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
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   0
                  Left            =   2580
                  Style           =   1  'Graphical
                  TabIndex        =   36
                  Top             =   990
                  Width           =   375
               End
               Begin VB.CommandButton cmdOrg 
                  Caption         =   "..."
                  Height          =   320
                  Index           =   2
                  Left            =   2160
                  TabIndex        =   32
                  Top             =   600
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtOrgName 
                  Height          =   315
                  Index           =   2
                  Left            =   2550
                  TabIndex        =   33
                  TabStop         =   0   'False
                  Top             =   600
                  Width           =   3300
                  _ExtentX        =   5821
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   0
                  Left            =   1470
                  TabIndex        =   35
                  Top             =   990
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
                  Index           =   2
                  Left            =   1470
                  TabIndex        =   31
                  Top             =   600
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
                  Index           =   1
                  Left            =   3330
                  TabIndex        =   38
                  Top             =   990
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
               Begin VB.Label labReqStatus 
                  BackStyle       =   0  'Transparent
                  Caption         =   "สถานะการทำฏีกา"
                  Height          =   195
                  Left            =   180
                  TabIndex        =   40
                  Top             =   1410
                  Width           =   1215
               End
               Begin VB.Label Label33 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ถึง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   3075
                  TabIndex        =   37
                  Top             =   1050
                  Width           =   180
               End
               Begin VB.Label Label31 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ปีงบประมาณ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   525
                  TabIndex        =   28
                  Top             =   270
                  Width           =   870
               End
               Begin VB.Label Label35 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "สิ้นสุด ณ วันที่"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   450
                  TabIndex        =   34
                  Top             =   1050
                  Width           =   945
               End
               Begin VB.Label Label34 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วยงาน"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   705
                  TabIndex        =   30
                  Top             =   660
                  Width           =   690
               End
            End
            Begin VB.Label lblPaperSize 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ขนาดกระดาษ A4"
               Height          =   195
               Left            =   4320
               TabIndex        =   322
               Top             =   4440
               Width           =   1200
            End
         End
         Begin VB.Frame franame 
            BackColor       =   &H00FFFFFF&
            Height          =   705
            Left            =   120
            TabIndex        =   4
            Top             =   120
            Width           =   5895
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
               TabIndex        =   5
               Top             =   120
               Width           =   5805
            End
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   6015
         Left            =   120
         TabIndex        =   1
         Top             =   150
         Width           =   5340
         Begin MSComctlLib.TreeView treeReport 
            Height          =   5655
            Left            =   120
            TabIndex        =   2
            Top             =   210
            Width           =   5115
            _ExtentX        =   9022
            _ExtentY        =   9975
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
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00FF0000&
         Height          =   585
         Left            =   120
         TabIndex        =   323
         Top             =   6300
         Width           =   6045
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1140
            TabIndex        =   325
            Top             =   180
            Width           =   4185
            _ExtentX        =   7382
            _ExtentY        =   556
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
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Height          =   375
            Left            =   5400
            TabIndex        =   326
            Top             =   150
            Width           =   375
         End
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File :"
            Height          =   285
            Left            =   120
            TabIndex        =   324
            Top             =   210
            Width           =   1095
         End
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   6300
         Top             =   6390
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
      Begin VB.CommandButton cmdExportFile 
         Caption         =   "นำลงไฟล์"
         Height          =   375
         Left            =   6960
         TabIndex        =   327
         Top             =   6480
         Width           =   1455
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   6960
         TabIndex        =   328
         Top             =   6480
         Width           =   1455
      End
   End
End
Attribute VB_Name = "frmACCS523"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS523"
Private Const SCREEN_ID As String = "ACCS523"
Private Const TITLE_NAME As String = "รายงาน"

'********** MASK ORG **********
Private Const INDEX_ORG_R501 As Integer = 0
Private Const INDEX_ORG_R503 As Integer = 1
Private Const INDEX_ORG_R508 As Integer = 2
Private Const INDEX_ORG_R510 As Integer = 3
Private Const INDEX_ORG_R511 As Integer = 4
Private Const INDEX_ORG_R516 As Integer = 5
Private Const INDEX_ORG_R518 As Integer = 6
Private Const INDEX_ORG_R512 As Integer = 7
Private Const INDEX_ORG_R514 As Integer = 8
Private Const INDEX_ORG_R309 As Integer = 9
Private Const INDEX_ORG_R316 As Integer = 10
Private Const INDEX_ORG_R317 As Integer = 11
Private Const INDEX_ORG_R313 As Integer = 12
Private Const INDEX_ORG_R212_F As Integer = 13
Private Const INDEX_ORG_R212_T As Integer = 14
Private Const INDEX_ORG_R319 As Integer = 15
Private Const INDEX_ORG_R321 As Integer = 16
Private Const INDEX_ORG_R314 As Integer = 17
Private Const INDEX_ORG_R224 As Integer = 18
Private Const INDEX_ORG_R225 As Integer = 19

'********** TEXT YEAR **********
Private Const INDEX_YEAR_R501 As Integer = 0
Private Const INDEX_YEAR_R503 As Integer = 1
Private Const INDEX_MONTHYEAR_R503 As Integer = 2
Private Const INDEX_YEAR_R508 As Integer = 3
Private Const INDEX_YEAR_R509 As Integer = 4
Private Const INDEX_YEAR_R510 As Integer = 5
Private Const INDEX_YEAR_R511 As Integer = 6
Private Const INDEX_YEAR_R516 As Integer = 7
Private Const INDEX_YEAR_R518 As Integer = 8
Private Const INDEX_YEAR_R519 As Integer = 9
Private Const INDEX_YEAR_R512 As Integer = 10
Private Const INDEX_YEAR_R514 As Integer = 11
Private Const INDEX_YEAR_R520 As Integer = 12
Private Const INDEX_YEAR_R309 As Integer = 13
Private Const INDEX_YEAR_R316 As Integer = 14
Private Const INDEX_YEAR_R317 As Integer = 15
Private Const INDEX_YEAR_R313 As Integer = 16
Private Const INDEX_YEAR_R212 As Integer = 17
Private Const INDEX_YEAR_R319 As Integer = 18
Private Const INDEX_YEAR_R224 As Integer = 19
Private Const INDEX_YEAR_R225 As Integer = 20
Private Const INDEX_YEAR_R131 As Integer = 21

'********** SEQ NO ***********
Private Const INDEX_PERIOD_R501 As Integer = 0
Private Const INDEX_PERIOD_R509 As Integer = 1
Private Const INDEX_PERIOD_R510 As Integer = 2
Private Const INDEX_PERIOD_R516 As Integer = 3
Private Const INDEX_PERIOD_R512 As Integer = 4

Private Const INDEX_PERIOD_R501_TO As Integer = 5
Private Const INDEX_PERIOD_R509_TO As Integer = 6
Private Const INDEX_PERIOD_R512_TO As Integer = 7


'*********** COMBO BOOK BANK ***********
Private Const INDEX_BOOKBANK_R503 As Integer = 0

'*********** COMBO MONTH ************
Private Const INDEX_MONTH_R503 As Integer = 0

'*********** MASK DATE ***********
Private Const INDEX_DATE_R508_FROM As Integer = 0
Private Const INDEX_DATE_R508_TO As Integer = 1
Private Const INDEX_DATE_R511_FROM As Integer = 2
Private Const INDEX_DATE_R511_TO As Integer = 3
Private Const INDEX_DATE_R309_FROM As Integer = 4
Private Const INDEX_DATE_R309_TO As Integer = 5
Private Const INDEX_DATE_R316_FROM As Integer = 6
Private Const INDEX_DATE_R316_TO As Integer = 13
Private Const INDEX_DATE_R317_FROM As Integer = 7
Private Const INDEX_DATE_R317_TO As Integer = 14
Private Const INDEX_DATE_R313_FROM As Integer = 8
Private Const INDEX_DATE_R313_TO As Integer = 9
Private Const INDEX_DATE_R321_FROM As Integer = 10
Private Const INDEX_DATE_R321_TO As Integer = 11
Private Const INDEX_DATE_R314_FROM As Integer = 12

'*********** COMBO RENTER TYPE ***********
Private Const INDEX_RENTER_TYPE_R509 As Integer = 0
Private Const INDEX_RENTER_TYPE_R212 As Integer = 1

'*********** TEXT RENTER CODE ***********
Private Const INDEX_RENTER_CODE_R509 As Integer = 0
Private Const INDEX_RENTER_CODE_R212 As Integer = 1

'*********** COMBO BOOK BANK TYPE ***********
Private Const INDEX_BOOK_BANK_TYPE_R501 As Integer = 0
Private Const INDEX_BOOK_BANK_TYPE_R309 As Integer = 1
Private Const INDEX_BOOK_BANK_TYPE_R316 As Integer = 2

Private mLock As clsLockUI
Private rpt As clsReport

Private mErrCode As Long
Private FlagSelectRpt As Boolean
Private flagPrint As Boolean
Private mCArray_Cbo As CgrdArray
Private mCreaditor() As CreditorType
Private mArray_cbo As CgrdArray
Private mClsExpense As clsExpense
Private mCurrentReport As String

Private Enum COL
   C_SUPPLIER_ID
   C_SUPPLIER_CODE
   C_SUPPLIER_NAME
   C_COUNT
End Enum

Private Enum ECOL
      C_ACC_CODE
      C_ACC_NAME
      C_BEFORE_DR_AMT
      C_BEFORE_CR_AMT
      C_OCTOBER_DR_AMT
      C_OCTOBER_CR_AMT
      C_NOVEMBER_DR_AMT
      C_NOVEMBER_CR_AMT
      C_DECEMBER_DR_AMT
      C_DECEMBER_CR_AMT
      C_JANUARY_DR_AMT
      C_JANUARY_CR_AMT
      C_FEBUARY_DR_AMT
      C_FEBUARY_CR_AMT
      C_MARCH_DR_AMT
      C_MARCH_CR_AMT
      C_APRIL_DR_AMT
      C_APRIL_CR_AMT
      C_MAY_DR_AMT
      C_MAY_CR_AMT
      C_JUNE_DR_AMT
      C_JUNE_CR_AMT
      C_JULY_DR_AMT
      C_JULY_CR_AMT
      C_AUGUST_DR_AMT
      C_AUGUST_CR_AMT
      C_SEPTEMBER_DR_AMT
      C_SEPTEMBER_CR_AMT
      C_AFTER_DR_AMT
      C_AFTER_CR_AMT
      C_CLOSE_DR_AMT
      C_CLOSE_CR_AMT
      C_AFTER_LAST_DR
      C_AFTER_LAST_CR
      C_COUNT
End Enum


Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function GetSupplier() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pdata(COL.C_COUNT) As String
Dim i As Long
Dim cls As clsPipeData

   GetSupplier = False
         
      pSASD = gSaSc.SASDAlloc
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrg(INDEX_ORG_R514).tag) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE", txtSupplierCode.Text) Then GoTo BEFORE_EXIT
   
      If Not modUtil.CallService(gSaSc, "A1_LstSupplier", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
      
      RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
      
      Set cls = New clsPipeData
      Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
      
      Call cls.SetValue(COL.C_SUPPLIER_ID, "SUPPLIER_ID")
      Call cls.SetValue(COL.C_SUPPLIER_CODE, "SUPPLIER_CODE")
      Call cls.SetValue(COL.C_SUPPLIER_NAME, "SUPPLIER_NAME")

      txtSupplierCode.tag = cls.GetValue(COL.C_SUPPLIER_ID)
      txtSupplierName.Text = cls.GetValue(COL.C_SUPPLIER_NAME)
   
   GetSupplier = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetSupplier")
   Err.Raise gErrhandler.LastErrNo, "GetSupplier", gErrhandler.LastErrMsg
End Function

Private Sub setFrameCondition()
On Error GoTo ErrHandle

Dim X As Integer

      ' "ACCR501", "ACCR502", "ACCR504", "ACCR505", "ACCR506", "ACCR507", "ACCR513", "ACCR527","ACCR528"
      FrameCondition(0).height = 1550
      ' "ACCR503"
      FrameCondition(1).height = 2000
      ' "ACCR508", "ACCR515", "ACCR125"
      FrameCondition(2).height = 1965
      ' "ACCR509"
      FrameCondition(3).height = 2415
      ' "ACCR510"
      FrameCondition(4).height = 2000
      ' "ACCR511"
      FrameCondition(5).height = 2055
      ' "ACCR516", "ACCR517"
      FrameCondition(6).height = 1900
      ' "ACCR518"
      FrameCondition(7).height = 1200
      ' "ACCR519"
      FrameCondition(8).height = 800
      ' "ACCR512"
      FrameCondition(9).height = 2055
      ' "ACCR514", "ACCR526"
      FrameCondition(10).height = 1600
      ' "ACCR520", "ACCR521", "ACCR522", "ACCR523", "ACCR524", "ACCR525"
      FrameCondition(11).height = 1900
      ' "ACCR309"
      FrameCondition(12).height = 2155
      ' "ACCR316"
      FrameCondition(13).height = 2155
      ' "ACCR317", "ACCR318"
      FrameCondition(14).height = 1600
      ' "ACCR313"
      FrameCondition(15).height = 2000
       ' "ACCR212"
      FrameCondition(16).height = 2475
       ' "ACCR319"
      FrameCondition(17).height = 2460
        ' "ACCR321"
      FrameCondition(18).height = 1665
      ' "ACCR314"
      FrameCondition(19).height = 1335
      ' "ACCF224"
      FrameCondition(20).height = 2025
      '"ACCF225"
      FrameCondition(21).height = 1775
      '"ACCR131"
      FrameCondition(22).height = 2535
       '"ACCR537"
      FrameCondition(23).height = 2415
      '"ACCR538"
      FrameCondition(24).height = 2295
            
   For X = 0 To FrameCondition.count - 1
      FrameCondition(X).Left = 90
      FrameCondition(X).Top = 210
      FrameCondition(X).Width = 5700
      FrameCondition(X).Visible = False
      FrameCondition(X).BackColor = &HC0FFFF
      FrameCondition(X).Caption = ""
   Next X

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setFrameCondition")
   Err.Raise gErrhandler.LastErrNo, "setFrameCondition", gErrhandler.LastErrMsg
End Sub


'==================== TreeView ====================
Private Sub LoadReport()
On Error GoTo ErrHandle
    Dim i As Long
'    Dim X As Integer
      
   i = 0
   treeReport.Nodes.Clear
   treeReport.Nodes.Add , tvwFirst, "ACCS523", TITLE_NAME
   
   Call setFrameCondition
   
   With treeReport
   
         '1****
         .Nodes.Add "ACCS523", tvwChild, "ACCR309", (i + 1) & ". รายงานแบบ EF1 (ใบสั่งจ่ายเช็ค)"
         i = i + 1
          '2****
         .Nodes.Add "ACCS523", tvwChild, "ACCR501", (i + 1) & ". รายงานแบบ EF2 (แบบสรุปใบสั่งจ่ายเช็ค)"
         i = i + 1
         ' 3 *****
         .Nodes.Add "ACCS523", tvwChild, "ACCR316", (i + 1) & ". รายงานแบบ EF3 (ใบนำฝากธนาคาร )"
         i = i + 1
         '4****
         .Nodes.Add "ACCS523", tvwChild, "ACCR502", (i + 1) & ". รายงานแบบ EF4 (สรุปใบนำฝากธนาคาร)"
         i = i + 1
         '5****
         .Nodes.Add "ACCS523", tvwChild, "ACCR503", (i + 1) & ". รายงานแบบ EF5 (งบเปรียบเทียบยอดธนาคาร / เงินฝากคลัง)"
         i = i + 1
         '6****
         .Nodes.Add "ACCS523", tvwChild, "ACCR317", (i + 1) & ". รายงานแบบ EF6 (ใบสำคัญเงินสดจ่าย)"
         i = i + 1
         '7****
         .Nodes.Add "ACCS523", tvwChild, "ACCR504", (i + 1) & ". รายงานแบบ EF7 (แบบสรุปใบสำคัญเงินสดจ่าย)"
         i = i + 1
        '8***
         .Nodes.Add "ACCS523", tvwChild, "ACCR318", (i + 1) & ". รายงานแบบ EF8 (ใบสำคัญเงินสดรับ)"
         i = i + 1
         '9****
         .Nodes.Add "ACCS523", tvwChild, "ACCR505", (i + 1) & ". รายงานแบบ EF9 (แบบสรุปใบสำคัญเงินสดรับ)"
         i = i + 1
         '10****
         .Nodes.Add "ACCS523", tvwChild, "ACCR125", (i + 1) & ". รายงานแบบ EF10 (ใบสำคัญเจ้าหนี้)"
         i = i + 1
         '11****
         .Nodes.Add "ACCS523", tvwChild, "ACCR506", (i + 1) & ". รายงานแบบ EF11 (แบบสรุปใบสำคัญเจ้าหนี้)"
         i = i + 1
         '12****
         .Nodes.Add "ACCS523", tvwChild, "ACCR507", (i + 1) & ". รายงานแบบ EF12 (รายละเอียดค่าใช้จ่ายค้างจ่าย)"
         i = i + 1
          ' 13 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCR313", (i + 1) & ". รายงานแบบ EF13 (ใบสำคัญเงินรองจ่าย)"
         i = i + 1
         '14 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCR508", (i + 1) & ". รายงานแบบ EF14 (แบบสรุปใบสำคัญเงินรองจ่าย)"
         i = i + 1
         '15 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCR509", (i + 1) & ". รายงานแบบ EF16 (แบบสรุปใบแจ้งหนี้ค่าเช่า)"
         i = i + 1
         '16****
         .Nodes.Add "ACCS523", tvwChild, "ACCR510", (i + 1) & ". รายงานแบบ EF17 (แบบสรุปการผ่านรายการไปบัญชีแยกประเภท)"
         i = i + 1
         '17****
         .Nodes.Add "ACCS523", tvwChild, "ACCR511", (i + 1) & ". รายงานแบบ EF18 (รายวันทั่วไป)"
         i = i + 1
         '18****
         .Nodes.Add "ACCS523", tvwChild, "ACCR512", (i + 1) & ". รายงานแบบ EF19 (แยกประเภททั่วไป)"
         i = i + 1
         '19****
         .Nodes.Add "ACCS523", tvwChild, "ACCR513", (i + 1) & ". รายงานแบบ EF20 (รายงานยอดคงเหลือบัญชีแยกประเภททั่วไป)"
         i = i + 1
        '20****
         .Nodes.Add "ACCS523", tvwChild, "ACCE520", (i + 1) & ". รายงานแบบ EF20 (เปรียบเทียบ 12 เดือน)"
         i = i + 1
         '21****
         .Nodes.Add "ACCS523", tvwChild, "ACCR527", (i + 1) & ". รายงานแบบ EF20 (แบบ Pool)"
         i = i + 1
         '22****
         .Nodes.Add "ACCS523", tvwChild, "ACCR528", (i + 1) & ". รายงานแบบ EF20 (แยกตามส่วนกลาง, ภูมิภาค)"
         i = i + 1
         '23****
         .Nodes.Add "ACCS523", tvwChild, "ACCR514", (i + 1) & ". รายงานแบบ EF21 (บัญชีย่อยเจ้าหนี้)"
         i = i + 1
         ' 24 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCR212", (i + 1) & ". รายงานแบบ EF22 (บัญชีย่อยลูกหนี้ค่าเช่า)"
         i = i + 1
         ' 25 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCR319", (i + 1) & ". รายงานแบบ EF23 (บัญชีย่อยลูกหนี้เงินรองจ่าย)"
         i = i + 1
         ' 26 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCF224", (i + 1) & ". รายงานแบบ EF24 (บัญชีย่อยเงินประกันสัญญา)"
         i = i + 1
         ' 27 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCF225", (i + 1) & ". รายงานแบบ EF25 (บัญชีย่อยเงินประกันตัวลูกจ้าง)"
         i = i + 1
         ' 28****
         .Nodes.Add "ACCS523", tvwChild, "ACCR321", (i + 1) & ". รายงานแบบ EF26 (ทะเบียนคุมเงินสำรองจ่าย)"
         i = i + 1
           ' 29 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCR310", (i + 1) & ". รายงานแบบ EF27 (รายละเอียดการรับจ่ายเงินประจำวัน)"
         i = i + 1
         ' 30 ****
         .Nodes.Add "ACCS523", tvwChild, "ACCR314", (i + 1) & ". รายงานแบบ EF28 (รายงานเงินคงเหลือประจำวัน)"
         i = i + 1
         '31***
         .Nodes.Add "ACCS523", tvwChild, "ACCR515", (i + 1) & ". รายงานใบสำคัญค้างจ่าย"
         i = i + 1
         '32***
         .Nodes.Add "ACCS523", tvwChild, "ACCR131", (i + 1) & ". รายงานผลการใช้จ่ายเงินแยกตามค่าใช้จ่าย"
         i = i + 1
         '33***
         .Nodes.Add "ACCS523", tvwChild, "ACCR516", (i + 1) & ". รายงานกระดาษทำการรายเดือน"
         i = i + 1
         '34***
         .Nodes.Add "ACCS523", tvwChild, "ACCR517", (i + 1) & ". รายงานกระดาษทำการรายเดือนสะสม"
         i = i + 1
         '35***
         .Nodes.Add "ACCS523", tvwChild, "ACCR518", (i + 1) & ". รายงานงบทดลอง รายปี (รายหน่วยงาน)"
         i = i + 1
         '36***
         .Nodes.Add "ACCS523", tvwChild, "ACCR519", (i + 1) & ". รายงานงบทดลอง รายปี (รวม)"
         i = i + 1
         '37***
         .Nodes.Add "ACCS523", tvwChild, "ACCR529", (i + 1) & ". งบทดลอง (แบบ บช 05)"
         i = i + 1
         '38***
         .Nodes.Add "ACCS523", tvwChild, "ACCR520", (i + 1) & ". รายงานงบ"
         i = i + 1
         '39***
         .Nodes.Add "ACCS523", tvwChild, "ACCR522", (i + 1) & ". รายงานรายละเอียดลูกหนี้ค่าเช่ารายตัว"
         i = i + 1
         '40***
         .Nodes.Add "ACCS523", tvwChild, "ACCR537", (i + 1) & ". รายงานสรุปลูกหนี้คงค้างและเจ้าหนี้คงค้าง"
         i = i + 1
         '41***
         .Nodes.Add "ACCS523", tvwChild, "ACCR538", (i + 1) & ". รายงานรายการบัญชีแยกประเภททั่วไป"
         i = i + 1
         
   End With
'   Call SetTreePermission(mSCREEN_NO, treeReport, gCurrBudgetEquipType)
   treeReport.Nodes(1).Expanded = True 'แสดงทั้งหมด ของ Tree
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   Err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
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
            treeReport.Nodes.Item(i).tag = Permission(j).Status 'Found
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


Private Sub DefaultYear(txtBgYear As SmartTextBox, comboMonth As ComboBox, textYear As SmartTextBox)
On Error GoTo ErrHandle

   Dim intListIndex As Integer
   Dim intPlusFreeList As Integer

   If Len(txtBgYear.Text) <> 4 Then
      GoTo BEFORE_EXIT
   End If
   
   If comboMonth.List(0) = "" Then
      intPlusFreeList = 0
   Else
      intPlusFreeList = 1
   End If
   
   intListIndex = comboMonth.listindex + intPlusFreeList
   
   Select Case intListIndex
      Case 1, 2, 3  'October - December
         textYear.Text = val(txtBgYear.Text) - 1
      Case 4, 5, 6, 7, 8, 9, 10, 11, 12 'January - September
         textYear.Text = txtBgYear.Text
      Case Else
         textYear.Text = ""
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefaultYear")
   Err.Raise gErrhandler.LastErrNo, "DefaultYear", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Long

      lblReport.Caption = ""
      FlagSelectRpt = False
      cmdPrint.Enabled = False
      cmdPreview.Enabled = False
      chkToFile.Enabled = False
      txtToFile.Locked = True
      cmdToFile.Enabled = False
      cmdExportFile.Visible = False
         
      For i = 0 To cmdDate.count - 1
         cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
      Next
      
      For i = 0 To cboPeriod.UBound
         If Not cboPeriod.Item(i) Is Nothing Then
            If i = 5 Or i = 6 Or i = 7 Then  ' ToPeriod
               Call LoadComboBudgetMonth(cboPeriod(i), True, True)
            Else
               Call LoadComboBudgetMonth(cboPeriod(i), True, False)
            End If
         End If
      Next i
      
      For i = 0 To cboMonth.count - 1
         Call LoadComboBudgetMonth(cboMonth(i), False, False)
      Next i
      
      For i = 0 To cboRenterType.count - 1
         cboRenterType(i).Clear
         cboRenterType(i).AddItem RENTER_TYPE_DESC_A
         cboRenterType(i).AddItem RENTER_TYPE_DESC_B
         cboRenterType(i).AddItem RENTER_TYPE_DESC_C
         cboRenterType(i).AddItem RENTER_TYPE_DESC_D
         cboRenterType(i).AddItem "ทั้งหมด"
      Next i
      
     
      cboPassFrom.Clear
      cboPassFrom.AddItem ""
      cboPassFrom.AddItem "EF1"
      cboPassFrom.AddItem "EF3"
      cboPassFrom.AddItem "EF6"
      cboPassFrom.AddItem "EF8"
      cboPassFrom.AddItem "EF10"
      cboPassFrom.AddItem "EF13"
      
      cboReportType.Clear
      cboReportType.AddItem "รายหน่วยงาน"
      cboReportType.AddItem "รวมของทุกหน่วยงานภูมิภาค"
      cboReportType.AddItem "รวมทุกหน่วยงาน"
      
      cboGroup.Clear
      cboGroup.AddItem "ส่วนกลาง"
      cboGroup.AddItem "ภูมิภาค"
      
      cboSrhFlag.Clear
      cboSrhFlag.AddItem "แสดงข้อมูลแยกตามหน่วยงานในต้นสังกัด"
      cboSrhFlag.AddItem "แสดงผลรวมของแต่ละต้นสังกัด"
            
      cboBailType.Clear
      cboBailType.AddItem "ทั้งหมด"
      cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาดเครื่องจักร"
      cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาดพัสดุชำรุด"
      cboBailType.AddItem "เงินประกันสัญญาอื่นๆ"
      cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาดครุภัณฑ์"
      cboBailType.AddItem "เงินหลักประกันสู้ราคาขายทอดตลาดอาคาร / สำนักงาน"
      cboBailType.listindex = 0
      
      cboRefDocType.Clear
      cboRefDocType.AddItem ""
      cboRefDocType.AddItem "โอนขายบิล (ส่วนกลางโอนขายบิลให้ภูมิภาค)"
      cboRefDocType.AddItem "รับเงินโอนขายบิล"
      cboRefDocType.AddItem "โอนเงินงบประมาณเหลือจ่ายคืนส่วนกลาง"
      cboRefDocType.AddItem "บันทึกรับเงินโอนคืนส่วนกลาง"
      cboRefDocType.AddItem "หักเงินงบประมาณ"
      cboRefDocType.AddItem "บันทึกวันที่ได้รับเงินโอนจากฏีกา"
      cboRefDocType.AddItem "จ่ายเช็ค / ยกเลิกจ่ายเช็ค"
      cboRefDocType.AddItem "แจ้งหนี้ค่าเช่า "
      cboRefDocType.AddItem "เพิ่มหนี้ค่าเช่า"
      cboRefDocType.AddItem "ลดหนี้ค่าเช่า"
      cboRefDocType.AddItem "ยกเลิกใบเสร็จรับเงิน"
      cboRefDocType.AddItem "บันทึกนำส่งเงิน"
      cboRefDocType.AddItem "บันทึกตั้งลูกหนี้อุบัติเหตุ"
      cboRefDocType.AddItem "บันทึกยืนยันรายได้ค่าเช่ารอถอนคืน"
      cboRefDocType.AddItem "ขอถอนคืนเงิน (กรณีอนุมัติเท่านั้นที่ลงบัญชี)"
      cboRefDocType.AddItem "บันทึกรับเงินรายได้"
      cboRefDocType.AddItem "รับชดใช้ใบสำคัญตามสัญญายืมเงินรองจ่าย"
      cboRefDocType.AddItem "นำฝากเงินเบิกเกินส่งคืน"
      cboRefDocType.AddItem "บันทึกปรับปรุงบัญชี"
      cboRefDocType.AddItem "สรุปค่าเสื่อมราคาสินทรัพย์เครื่องจักรกล(ประจำเดือน)"
      cboRefDocType.AddItem "สรุปค่าเสื่อมราคาสินทรัพย์เครื่องใช้สำนักงาน(ประจำเดือน)"
      cboRefDocType.AddItem "สรุปค่าเสื่อมราคาสินทรัพย์อาคารสถานที่(ประจำเดือน)"
      cboRefDocType.AddItem "สรุปบัญชี ซื้ออะไหล่(ประจำปี)"
      cboRefDocType.AddItem "สรุปบัญชี ค่าใช้จ่ายอะไหล่(ประจำปี) "
      cboRefDocType.AddItem "สรุปบัญชี จำหน่ายสินทรัพย์เครื่องจักรกล(ประจำปี)"
      cboRefDocType.AddItem "สรุปบัญชี จำหน่ายสินทรัพย์เครื่องใช้สำนักงาน(ประจำปี)"
      cboRefDocType.AddItem "สรุปบัญชี จำหน่ายสินทรัพย์อาคารสถานที่(ประจำปี)"
      cboRefDocType.listindex = 0
      
      cboReqStatus.Clear
      cboReqStatus.AddItem "ทั้งหมด"
      cboReqStatus.AddItem "ทำฏีกาแล้ว"
      cboReqStatus.AddItem "ยังไม่ทำฏีกา"
      
      cboDataGroup.Clear
      cboDataGroup.AddItem "ทั้งหมด"
      cboDataGroup.AddItem "ลูกหนี้คงค้าง"
      cboDataGroup.AddItem "เจ้าหนี้ค้างจ่าย"
      cboDataGroup.listindex = 0

      Set mCArray_Cbo = New CgrdArray
      Call mCArray_Cbo.Init(COL_BOOK_BANK.count)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData_Preview() As Boolean
   On Error GoTo ErrHandle

   Dim eERR         As Enum_ErrorType
   Dim sPrintFormat As String
   
   ValidateData_Preview = False
   
   Select Case mCurrentReport
      
      Case "ACCR212"
        If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R212).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R212).Visible And txtYear(INDEX_YEAR_R212).Enabled Then
               txtYear(INDEX_YEAR_R212).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If Not AccValidate_Org_FromTo_Ex(mskOrg(INDEX_ORG_R212_F), txtOrgName(INDEX_ORG_R212_F), mskOrg(INDEX_ORG_R212_T), txtOrgName(INDEX_ORG_R212_T), "ลูกหนี้ของหน่วยงาน", "ลูกหนี้ของหน่วยงาน (ถึง)", True, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskOrg(INDEX_ORG_R212_F).Visible And mskOrg(INDEX_ORG_R212_F).Enabled Then
                  mskOrg(INDEX_ORG_R212_F).SetFocus
               End If
            Else
               If mskOrg(INDEX_ORG_R212_T).Visible And mskOrg(INDEX_ORG_R212_T).Enabled Then
                  mskOrg(INDEX_ORG_R212_T).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Renter_Ex(cboRenterType(INDEX_RENTER_TYPE_R212), txtRenterCode(INDEX_RENTER_CODE_R212), txtRenterName(INDEX_RENTER_CODE_R212), "รหัสผู้เช่า") Then
            mLock.UnlockUI
            If txtRenterCode(INDEX_RENTER_CODE_R212).Visible And txtRenterCode(INDEX_RENTER_CODE_R212).Enabled Then
               txtRenterCode(INDEX_RENTER_CODE_R212).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         ' ==========================================================================================================
      Case "ACCF224"
        If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R224).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R224).Visible And txtYear(INDEX_YEAR_R224).Enabled Then
               txtYear(INDEX_YEAR_R224).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R224), txtOrgName(INDEX_ORG_R224), "เจ้าหนี้ของหน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R224).Visible And mskOrg(INDEX_ORG_R224).Enabled Then
               mskOrg(INDEX_ORG_R224).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboCreditior.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, " ชื่อผู้ประกัน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboCreditior.Visible And cboCreditior.Enabled Then
               cboCreditior.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
         ' ==========================================================================================================
      Case "ACCF225"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R225).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R225).Visible And txtYear(INDEX_YEAR_R225).Enabled Then
               txtYear(INDEX_YEAR_R225).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R225), txtOrgName(INDEX_ORG_R225), "ลูกจ้างของหน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R225).Visible And mskOrg(INDEX_ORG_R225).Enabled Then
               mskOrg(INDEX_ORG_R225).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboEmployeeBail.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, " ชื่อลูกจ้าง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboEmployeeBail.Visible And cboEmployeeBail.Enabled Then
               cboEmployeeBail.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
         '   =========================================================================================================
      Case "ACCR309"
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R309), txtOrgName(INDEX_ORG_R309), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R309).Visible And mskOrg(INDEX_ORG_R309).Enabled Then
               mskOrg(INDEX_ORG_R309).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R309).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R309).Visible And txtYear(INDEX_YEAR_R309).Enabled Then
               txtYear(INDEX_YEAR_R309).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                                  
         If mskDate(INDEX_DATE_R309_FROM).Text = gConstMskDate And txtChNoFrom.Text = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, " เลขที่เช็ค หรือ ช่วงวันที่สั่งจ่ายเช็ค "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtChNoFrom.SetFocus
            GoTo BEFORE_EXIT
         End If
                  
         If txtChNoTo.Text = "" Then txtChNoTo.Text = txtChNoFrom.Text
         If mskDate(INDEX_DATE_R309_TO).Text = gConstMskDate Then mskDate(INDEX_DATE_R309_TO).Text = mskDate(INDEX_DATE_R309_FROM).Text
         
         If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R309_FROM).Text, txtYear(INDEX_YEAR_R309).Text, "วันที่", False) Then
            mLock.UnlockUI
            If mskDate(INDEX_DATE_R309_FROM).Visible And mskDate(INDEX_DATE_R309_FROM).Enabled Then
               mskDate(INDEX_DATE_R309_FROM).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R309_TO).Text, txtYear(INDEX_YEAR_R309).Text, "วันที่ (ถึง)", False) Then
            mLock.UnlockUI
            If mskDate(INDEX_DATE_R309_TO).Visible And mskDate(INDEX_DATE_R309_TO).Enabled Then
               mskDate(INDEX_DATE_R309_TO).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_DATE_R309_FROM), mskDate(INDEX_DATE_R309_TO), "วันที่สั่งจ่ายเช็ค", "ถึง", , , , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(INDEX_DATE_R309_FROM).Visible And mskDate(INDEX_DATE_R309_FROM).Enabled Then
                  mskDate(INDEX_DATE_R309_FROM).SetFocus
               End If
            Else
               If mskDate(INDEX_DATE_R309_TO).Visible And mskDate(INDEX_DATE_R309_TO).Enabled Then
                  mskDate(INDEX_DATE_R309_TO).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If

         '     ===================================================================================
      Case "ACCR313"
      
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R313), txtOrgName(INDEX_ORG_R313), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R313).Visible And mskOrg(INDEX_ORG_R313).Enabled Then
               mskOrg(INDEX_ORG_R313).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R313).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R313).Visible And txtYear(INDEX_YEAR_R313).Enabled Then
               txtYear(INDEX_YEAR_R313).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mskDate(INDEX_DATE_R313_TO).Text = gConstMskDate Then mskDate(INDEX_DATE_R313_TO).Text = mskDate(INDEX_DATE_R313_FROM).Text
                 
         If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_DATE_R313_FROM), mskDate(INDEX_DATE_R313_TO), "วันที่รับเงินยืมทดรองจ่าย", "ถึง", True, False, , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(INDEX_DATE_R313_FROM).Visible And mskDate(INDEX_DATE_R313_FROM).Enabled Then
                  mskDate(INDEX_DATE_R313_FROM).SetFocus
               End If
            Else
               If mskDate(INDEX_DATE_R313_TO).Visible And mskDate(INDEX_DATE_R313_TO).Enabled Then
                  mskDate(INDEX_DATE_R313_TO).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If

         '  ===================================================================================
      Case "ACCR314"
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R314), txtOrgName(INDEX_ORG_R314), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R314).Visible And mskOrg(INDEX_ORG_R314).Enabled Then
               mskOrg(INDEX_ORG_R314).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_Date(mskDate(INDEX_DATE_R314_FROM), "วันที่ตรวจนับเงิน", True) Then
            mLock.UnlockUI
            mskDate(INDEX_DATE_R314_FROM).SetFocus
            GoTo BEFORE_EXIT
         End If
      
         '   ==================================================================================
      Case "ACCR316"
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R316), txtOrgName(INDEX_ORG_R316), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R316).Visible And mskOrg(INDEX_ORG_R316).Enabled Then
               mskOrg(INDEX_ORG_R316).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R316).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R316).Visible And txtYear(INDEX_YEAR_R316).Enabled Then
               txtYear(INDEX_YEAR_R316).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                         
         If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_DATE_R316_FROM), mskDate(INDEX_DATE_R316_TO), "วันที่นำฝาก", "ถึง", True, False, , eERR) Then
            mLock.UnlockUI
            Select Case eERR
               Case Enum_ErrorType.ERR_TYPE_FROM
                  If mskDate(INDEX_DATE_R316_FROM).Visible And mskDate(INDEX_DATE_R316_FROM).Enabled Then
                     mskDate(INDEX_DATE_R316_FROM).SetFocus
                  End If
               Case Enum_ErrorType.ERR_TYPE_TO
                  If mskDate(INDEX_DATE_R316_TO).Visible And mskDate(INDEX_DATE_R316_TO).Enabled Then
                     mskDate(INDEX_DATE_R316_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
               
         If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R316_FROM).Text, txtYear(INDEX_YEAR_R316).Text, "วันที่นำฝาก", False) Then
            mLock.UnlockUI
            If mskDate(INDEX_DATE_R316_FROM).Visible And mskDate(INDEX_DATE_R316_FROM).Enabled Then
               mskDate(INDEX_DATE_R316_FROM).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If mskDate(INDEX_DATE_R316_TO) <> gConstMskDate Then
            If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R316_TO).Text, txtYear(INDEX_YEAR_R316).Text, "ถึง", False) Then
               mLock.UnlockUI
               If mskDate(INDEX_DATE_R316_TO).Visible And mskDate(INDEX_DATE_R316_TO).Enabled Then
                  mskDate(INDEX_DATE_R316_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If

         '      ===============================================================================
      Case "ACCR317", "ACCR318"
         Dim lbDateName As String
              
         Select Case mCurrentReport
            Case "ACCR317"
               lbDateName = "วันที่จ่ายเงิน"
            Case "ACCR318"
               lbDateName = "วันที่รับเงิน"
         End Select
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R317), txtOrgName(INDEX_ORG_R317), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R317).Visible And mskOrg(INDEX_ORG_R317).Enabled Then
               mskOrg(INDEX_ORG_R317).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R317).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R317).Visible And txtYear(INDEX_YEAR_R317).Enabled Then
               txtYear(INDEX_YEAR_R317).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                        
         If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_DATE_R317_FROM), mskDate(INDEX_DATE_R317_TO), lbDateName, "ถึง", True, False, , eERR) Then
            mLock.UnlockUI
            Select Case eERR
               Case Enum_ErrorType.ERR_TYPE_FROM
                  If mskDate(INDEX_DATE_R317_FROM).Visible And mskDate(INDEX_DATE_R317_FROM).Enabled Then
                     mskDate(INDEX_DATE_R317_FROM).SetFocus
                  End If
               Case Enum_ErrorType.ERR_TYPE_TO
                  If mskDate(INDEX_DATE_R317_TO).Visible And mskDate(INDEX_DATE_R317_TO).Enabled Then
                     mskDate(INDEX_DATE_R317_TO).SetFocus
                  End If
            End Select
            GoTo BEFORE_EXIT
         End If
               
         If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R317_FROM).Text, txtYear(INDEX_YEAR_R317).Text, lbDateName, False) Then
            mLock.UnlockUI
            If mskDate(INDEX_DATE_R317_FROM).Visible And mskDate(INDEX_DATE_R317_FROM).Enabled Then
               mskDate(INDEX_DATE_R317_FROM).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If mskDate(INDEX_DATE_R317_TO).Text <> gConstMskDate Then
            If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R317_TO).Text, txtYear(INDEX_YEAR_R317).Text, lbDateName, False) Then
               mLock.UnlockUI
               If mskDate(INDEX_DATE_R317_TO).Visible And mskDate(INDEX_DATE_R317_TO).Enabled Then
                  mskDate(INDEX_DATE_R317_TO).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         '      ===============================================================================
      Case "ACCR319"

         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R319), txtOrgName(INDEX_ORG_R319), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R319).Visible And mskOrg(INDEX_ORG_R319).Enabled Then
               mskOrg(INDEX_ORG_R319).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
             
          If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R319).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R319).Visible And txtYear(INDEX_YEAR_R319).Enabled Then
               txtYear(INDEX_YEAR_R319).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If Trim$(txtCardIdAccr320.Text) = "" Then
            If Not AccValidate_Lengh(UnFormat_CardID(txtCardIdAccr320.Text), "เลขประจำตัวประชาชน", 13, 13) Then
               mLock.UnlockUI
               txtCardIdAccr320.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If

         If mskDocNoAccr320.Text <> "" And Len(mskDocNoAccr320.Text) <> Len(gConstBorrowDocNo) Then
            Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญาการยืมเงิน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mskDocNoAccr320.SetFocus
            GoTo BEFORE_EXIT
         End If
      
         '       ===============================================================================
      Case "ACCR321"
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R321), txtOrgName(INDEX_ORG_R321), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R321).Visible And mskOrg(INDEX_ORG_R321).Enabled Then
               mskOrg(INDEX_ORG_R321).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If

         If mskDate(INDEX_DATE_R321_TO).Text = gConstMskDate Then mskDate(INDEX_DATE_R321_TO).Text = mskDate(INDEX_DATE_R321_FROM).Text

         If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_DATE_R321_FROM), mskDate(INDEX_DATE_R321_TO), "วันที่บันทึกรายการ", "ถึง", True, False, , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(INDEX_DATE_R321_FROM).Visible And mskDate(INDEX_DATE_R321_FROM).Enabled Then
                  mskDate(INDEX_DATE_R321_FROM).SetFocus
               End If
            Else
               If mskDate(INDEX_DATE_R321_TO).Visible And mskDate(INDEX_DATE_R321_TO).Enabled Then
                  mskDate(INDEX_DATE_R321_TO).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
       
         '      ===============================================================================
      Case "ACCR501", "ACCR502", "ACCR504", "ACCR505", "ACCR506", "ACCR507", "ACCR513"
          
          If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R501).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R501).Visible And txtYear(INDEX_YEAR_R501).Enabled Then
               txtYear(INDEX_YEAR_R501).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R501), txtOrgName(INDEX_ORG_R501), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R501).Visible And mskOrg(INDEX_ORG_R501).Enabled Then
               mskOrg(INDEX_ORG_R501).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboPeriod(INDEX_PERIOD_R501).Text <> "" And cboPeriod(INDEX_PERIOD_R501_TO).Text = "" Then
            cboPeriod(INDEX_PERIOD_R501_TO).listindex = cboPeriod(INDEX_PERIOD_R501).listindex + 1
         End If
         
         If cboPeriod(INDEX_PERIOD_R501).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R501).Visible And cboPeriod(INDEX_PERIOD_R501).Enabled Then
               cboPeriod(INDEX_PERIOD_R501).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not cboPeriod(INDEX_PERIOD_R501).listindex <= (cboPeriod(INDEX_PERIOD_R501_TO).listindex - 1) Then
            MsgBox GetMsg(Invalid_Higher, "งวดที่", "งวดที่ (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R501).Visible And cboPeriod(INDEX_PERIOD_R501).Enabled Then
               cboPeriod(INDEX_PERIOD_R501).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboPeriod(INDEX_PERIOD_R501_TO).listindex = 0 Or cboPeriod(INDEX_PERIOD_R501_TO).listindex = -1 Then
            cboPeriod(INDEX_PERIOD_R501_TO).listindex = cboPeriod(INDEX_PERIOD_R501).listindex + 1 ' +FreeItem
         End If
         
   '      ===============================================================================
      Case "ACCR527", "ACCR528"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R501).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R501).Visible And txtYear(INDEX_YEAR_R501).Enabled Then
               txtYear(INDEX_YEAR_R501).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                  
         If cboPeriod(INDEX_PERIOD_R501).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R501).Visible And cboPeriod(INDEX_PERIOD_R501).Enabled Then
               cboPeriod(INDEX_PERIOD_R501).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If mCurrentReport = "ACCR527" Then
            If mskOrg(0).Text <> gConstOrgFormat And mskOrg(20).Text = gConstOrgFormat Then
               mskOrg(20).Text = mskOrg(0).Text
            End If
            
            If Not AccValidate_Org_FromTo_Ex(mskOrg(0), txtOrgName(0), mskOrg(20), txtOrgName(20), "ศูนย์ฯ ต้นสังกัด (Pool)", "ถึง", False, False, eERR) Then
               mLock.UnlockUI
               If eERR = ERR_TYPE_FROM Then
                  If mskOrg(0).Visible And mskOrg(0).Enabled Then
                     mskOrg(0).SetFocus
                  End If
               Else
                  If mskOrg(20).Visible And mskOrg(20).Enabled Then
                     mskOrg(20).SetFocus
                  End If
               End If
               GoTo BEFORE_EXIT
            End If
         End If
         
         '  ================================================================================
      Case "ACCE520"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R518).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R518).Visible And txtYear(INDEX_YEAR_R518).Enabled Then
               txtYear(INDEX_YEAR_R518).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R518), txtOrgName(INDEX_ORG_R518), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R518).Visible And mskOrg(INDEX_ORG_R518).Enabled Then
               mskOrg(INDEX_ORG_R518).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
         '      ===============================================================================
      Case "ACCR503"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R503).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R503).Visible And txtYear(INDEX_YEAR_R503).Enabled Then
               txtYear(INDEX_YEAR_R503).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R503), txtOrgName(INDEX_ORG_R503), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R503).Visible And txtYear(INDEX_ORG_R503).Enabled Then
               mskOrg(INDEX_ORG_R503).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboBookBank(INDEX_BOOKBANK_R503).ListCount < 1 Then
            Call LoadCboBookBank(cboBookBank(INDEX_BOOKBANK_R503), mCArray_Cbo, "", mskOrg(INDEX_ORG_R503).tag, False, False)
         End If
         
         If cboBookBank(INDEX_BOOKBANK_R503).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "บัญชีธนาคาร"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboBookBank(INDEX_BOOKBANK_R503).Visible And cboBookBank(INDEX_BOOKBANK_R503).Enabled Then
               cboBookBank(INDEX_BOOKBANK_R503).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not accValidate_MonthYear_InBudgetYear(cboMonth(INDEX_MONTH_R503), txtYear(INDEX_MONTHYEAR_R503), txtYear(INDEX_YEAR_R503), "เดือน / ปี", True) Then
            mLock.UnlockUI
            If cboMonth(INDEX_MONTH_R503).listindex >= 0 And Len(txtYear(INDEX_MONTHYEAR_R503).Text) <> 4 Then
               If txtYear(INDEX_MONTHYEAR_R503).Visible And txtYear(INDEX_MONTHYEAR_R503).Enabled Then
                  txtYear(INDEX_MONTHYEAR_R503).SetFocus
               End If
            Else
               If cboMonth(INDEX_MONTH_R503).Visible And cboMonth(INDEX_MONTH_R503).Enabled Then
                  cboMonth(INDEX_MONTH_R503).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         '      ===============================================================================
      Case "ACCR508", "ACCR515", "ACCR125", "ACCR310"
         Dim reqDateFr As Boolean
         reqDateFr = False
              
         If mCurrentReport = "ACCR125" Or mCurrentReport = "ACCR310" Then
            reqDateFr = True
         End If
               
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R508).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R508).Visible And txtYear(INDEX_YEAR_R508).Enabled Then
               txtYear(INDEX_YEAR_R508).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
               
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R508), txtOrgName(INDEX_ORG_R508), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R508).Visible And mskOrg(INDEX_ORG_R508).Enabled Then
               mskOrg(INDEX_ORG_R508).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
       
         If mCurrentReport = "ACCR515" Then
             If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R508_FROM).Text, txtYear(INDEX_YEAR_R508).Text, "วันที่", False) Then
                  mLock.UnlockUI
                  If mskDate(INDEX_DATE_R508_FROM).Visible And mskDate(INDEX_DATE_R508_FROM).Enabled Then
                     mskDate(INDEX_DATE_R508_FROM).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
         Else
               If mskDate(INDEX_DATE_R508_TO).Text = gConstMskDate Then mskDate(INDEX_DATE_R508_TO).Text = mskDate(INDEX_DATE_R508_FROM).Text
               
               If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R508_FROM).Text, txtYear(INDEX_YEAR_R508).Text, "วันที่", False) Then
                  mLock.UnlockUI
                  If mskDate(INDEX_DATE_R508_FROM).Visible And mskDate(INDEX_DATE_R508_FROM).Enabled Then
                     mskDate(INDEX_DATE_R508_FROM).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
                     
               If Not AccValidate_Date_InBudgetYear(mskDate(INDEX_DATE_R508_TO).Text, txtYear(INDEX_YEAR_R508).Text, "วันที่ (ถึง)", False) Then
                  mLock.UnlockUI
                  If mskDate(INDEX_DATE_R508_TO).Visible And mskDate(INDEX_DATE_R508_TO).Enabled Then
                     mskDate(INDEX_DATE_R508_TO).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
                                      
               If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_DATE_R508_FROM), mskDate(INDEX_DATE_R508_TO), "วันที่", "วันที่ (ถึง)", reqDateFr, , , eERR) Then
                  mLock.UnlockUI
                  If eERR = ERR_TYPE_FROM Then
                     If mskDate(INDEX_DATE_R508_FROM).Visible And mskDate(INDEX_DATE_R508_FROM).Enabled Then
                        mskDate(INDEX_DATE_R508_FROM).SetFocus
                     End If
                  Else
                     If mskDate(INDEX_DATE_R508_TO).Visible And mskDate(INDEX_DATE_R508_TO).Enabled Then
                        mskDate(INDEX_DATE_R508_TO).SetFocus
                     End If
                  End If
                  GoTo BEFORE_EXIT
               End If
         End If
         
         '      ===============================================================================
      Case "ACCR509"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R509).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R509).Visible And txtYear(INDEX_YEAR_R509).Enabled Then
               txtYear(INDEX_YEAR_R509).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboPeriod(INDEX_PERIOD_R509).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R509).Visible And cboPeriod(INDEX_PERIOD_R509).Enabled Then
               cboPeriod(INDEX_PERIOD_R509).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not cboPeriod(INDEX_PERIOD_R509).listindex <= (cboPeriod(INDEX_PERIOD_R509_TO).listindex - 1) Then
            MsgBox GetMsg(Invalid_Higher, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R501).Visible And cboPeriod(INDEX_PERIOD_R501).Enabled Then
               cboPeriod(INDEX_PERIOD_R501).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboPeriod(INDEX_PERIOD_R509_TO).listindex = 0 Or cboPeriod(INDEX_PERIOD_R509_TO).listindex = -1 Then
            cboPeriod(INDEX_PERIOD_R509_TO).listindex = cboPeriod(INDEX_PERIOD_R509).listindex + 1 ' +FreeItem
         End If
         
         If Not AccValidate_Renter_Ex(cboRenterType(INDEX_RENTER_TYPE_R509), txtRenterCode(INDEX_RENTER_CODE_R509), txtRenterName(INDEX_RENTER_CODE_R509), "ผู้เช่า") Then
            mLock.UnlockUI
            If txtRenterCode(INDEX_RENTER_CODE_R509).Visible And txtRenterCode(INDEX_RENTER_CODE_R509).Enabled Then
               txtRenterCode(INDEX_RENTER_CODE_R509).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      
         '      ===============================================================================
      Case "ACCR510"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R510).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R510).Visible And txtYear(INDEX_YEAR_R510).Enabled Then
               txtYear(INDEX_YEAR_R510).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboPeriod(INDEX_PERIOD_R510).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R510).Visible And cboPeriod(INDEX_PERIOD_R510).Enabled Then
               cboPeriod(INDEX_PERIOD_R510).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R510), txtOrgName(INDEX_ORG_R510), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R510).Visible And mskOrg(INDEX_ORG_R510).Enabled Then
               mskOrg(INDEX_ORG_R510).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtJournalNo.Text, "อ้างถึง", 1, 20, False) Then
            mLock.UnlockUI
            If txtJournalNo.Visible And txtJournalNo.Enabled Then
               txtJournalNo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         '      ===============================================================================
      Case "ACCR511"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R511).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R511).Visible And txtYear(INDEX_YEAR_R511).Enabled Then
               txtYear(INDEX_YEAR_R511).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R511), txtOrgName(INDEX_ORG_R511), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R511).Visible And mskOrg(INDEX_ORG_R511).Enabled Then
               mskOrg(INDEX_ORG_R511).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_DATE_R511_FROM), mskDate(INDEX_DATE_R511_TO), "วันที่บันทึก", "วันที่บันทึก (ถึง)", False, False, False, eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(INDEX_DATE_R511_FROM).Visible And mskDate(INDEX_DATE_R511_FROM).Enabled Then
                  mskDate(INDEX_DATE_R511_FROM).SetFocus
               End If
            Else
               If mskDate(INDEX_DATE_R511_TO).Visible And mskDate(INDEX_DATE_R511_TO).Enabled Then
                  mskDate(INDEX_DATE_R511_TO).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
         '      ===============================================================================
      Case "ACCR512"
         '=== ปีงบประมาณ ===
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R512).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R512).Visible And txtYear(INDEX_YEAR_R512).Enabled Then
               txtYear(INDEX_YEAR_R512).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
        '=== หน่วยงาน ===
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R512), txtOrgName(INDEX_ORG_R512), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R512).Visible And mskOrg(INDEX_ORG_R512).Enabled Then
               mskOrg(INDEX_ORG_R512).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         '===  งวดที่ (จาก) - งวดที่ (ถึง) ===
         If cboPeriod(INDEX_PERIOD_R512).Text <> "" And cboPeriod(INDEX_PERIOD_R512_TO).Text = "" Then
            cboPeriod(INDEX_PERIOD_R512_TO).listindex = cboPeriod(INDEX_PERIOD_R512).listindex + 1
         End If
         
         If cboPeriod(INDEX_PERIOD_R512).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R512).Visible And cboPeriod(INDEX_PERIOD_R512).Enabled Then
               cboPeriod(INDEX_PERIOD_R512).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not cboPeriod(INDEX_PERIOD_R512).listindex <= (cboPeriod(INDEX_PERIOD_R512_TO).listindex - 1) Then
            MsgBox GetMsg(Invalid_Higher, "งวดที่", "งวดที่ (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(INDEX_PERIOD_R512).Visible And cboPeriod(INDEX_PERIOD_R512).Enabled Then
               cboPeriod(INDEX_PERIOD_R512).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboPeriod(INDEX_PERIOD_R512_TO).listindex = 0 Or cboPeriod(INDEX_PERIOD_R512_TO).listindex = -1 Then
            cboPeriod(INDEX_PERIOD_R512_TO).listindex = cboPeriod(INDEX_PERIOD_R512).listindex + 1 ' +FreeItem
         End If
            
        '=== รหัสบัญชี ===
         If Not AccValidate_Account_Ex(txtYear(INDEX_YEAR_R512), txtAccCode(0), txtAccName(0), "รหัสบัญชี", True) Then
            mLock.UnlockUI
            If txtAccCode(0).Visible And txtAccCode(0).Enabled Then
               txtAccCode(0).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         '      ===============================================================================
      Case "ACCR514"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R514).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R514).Visible And txtYear(INDEX_YEAR_R514).Enabled Then
               txtYear(INDEX_YEAR_R514).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R514), txtOrgName(INDEX_ORG_R514), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R514).Visible And mskOrg(INDEX_ORG_R514).Enabled Then
               mskOrg(INDEX_ORG_R514).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         If Not AccValidate_Lengh(txtSupplierCode.Text, "ผู้ขาย", 4, 4, True) Then
            mLock.UnlockUI
            If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
               txtSupplierCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         If txtSupplierName.Text = "" Then
            If Not GetSupplier Then
               GoTo BEFORE_EXIT
            End If
         End If
            
         '      ===============================================================================
      Case "ACCR516", "ACCR517", "ACCR529"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R516).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R516).Visible And txtYear(INDEX_YEAR_R516).Enabled Then
               txtYear(INDEX_YEAR_R516).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If cboReportType.listindex = 0 Then 'รายหน่วยงาน
            If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R516), txtOrgName(INDEX_ORG_R516), "หน่วยงาน", True) Then
               mLock.UnlockUI
               Call CtrlSetFocus(mskOrg(INDEX_ORG_R516))
               GoTo BEFORE_EXIT
            End If
         End If
            
         If cboPeriod(INDEX_PERIOD_R516).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "เดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            Call CtrlSetFocus(cboPeriod(INDEX_PERIOD_R516))
            GoTo BEFORE_EXIT
         End If
            
         '      ===============================================================================
      Case "ACCR518"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R518).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R518).Visible And txtYear(INDEX_YEAR_R518).Enabled Then
               txtYear(INDEX_YEAR_R518).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R518), txtOrgName(INDEX_ORG_R518), "หน่วยงาน", True) Then
            mLock.UnlockUI
            If mskOrg(INDEX_ORG_R518).Visible And mskOrg(INDEX_ORG_R518).Enabled Then
               mskOrg(INDEX_ORG_R518).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         '      ===============================================================================
      Case "ACCR519"
          If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R519).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R519).Visible And txtYear(INDEX_YEAR_R519).Enabled Then
               txtYear(INDEX_YEAR_R519).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         '      ===============================================================================
      Case "ACCR520"
         If Not AccValidate_BudgetYear(txtYear(INDEX_YEAR_R520).Text, , True) Then
            mLock.UnlockUI
            If txtYear(INDEX_YEAR_R520).Visible And txtYear(INDEX_YEAR_R520).Enabled Then
               txtYear(INDEX_YEAR_R520).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not AccValidate_Lengh(txtReportCode.Text, lblReportCode.Caption, 7, 7, True) Then
            mLock.UnlockUI
            If txtReportCode.Visible And txtReportCode.Enabled Then
               txtReportCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
            
         If Trim$(txtReportName.Text) = "" Then
            If Not LoadDataReport(txtReportCode, txtReportName, sPrintFormat) Then
               mLock.UnlockUI
               If txtReportCode.Visible And txtReportCode.Enabled Then
                  txtReportCode.SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
            txtReportCode.tag = sPrintFormat
         End If
            
'      ===============================================================================
    Case "ACCR522"
         If Not AccValidate_BudgetYear(txtYear(4).Text, , True) Then
            mLock.UnlockUI
            If txtYear(4).Visible And txtYear(4).Enabled Then
               txtYear(4).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                  
         If cboPeriod(1).listindex < 0 Then
            MsgBox GetMsg(Missing_Data, "งวดที่"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If cboPeriod(1).Visible And cboPeriod(1).Enabled Then
               cboPeriod(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
                        
         If mskOrg(21).Text <> gConstOrgFormat And mskOrg(22).Text = gConstOrgFormat Then
            mskOrg(22).Text = mskOrg(21).Text
         End If
         
         If Not AccValidate_Org_FromTo_Ex(mskOrg(21), txtOrgName(21), mskOrg(22), txtOrgName(22), "ศูนย์ฯ ต้นสังกัด (Pool)", "ถึง", False, False, eERR) Then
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
   
    '      ===============================================================================
         Case "ACCR131"
            '=== ปีงบประมาณ ===
            If Not AccValidate_BudgetYear(txtYear(21).Text, , True) Then
                mLock.UnlockUI
                If txtYear(21).Visible And txtYear(21).Enabled Then
                   txtYear(21).SetFocus
                End If
                GoTo BEFORE_EXIT
             End If
            
            '=== ค่าใช้จ่าย ===
            If cboExpName.Text = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, Label76.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If cboExpName.Enabled = True Then cboExpName.SetFocus
               GoTo BEFORE_EXIT
            End If
         
            '=== หน่วยงาน ===
            If Not Global_Validate_OrgCode_FromTo(mskOrg(23), mskOrg(24), txtOrgName(23), txtOrgName(24), False, True, "หน่วยงาน (จาก)", "หน่วยงาน (ถึง)") Then
               mLock.UnlockUI
               GoTo BEFORE_EXIT
            End If
            
            '=== สิ้นสุด ณ วันที่ ===
            If Not AccValidate_Date(mskDate(15), "สิ้นสุด ณ วันที่", True) Then
                 mLock.UnlockUI
                 mskDate(15).SetFocus
                 GoTo BEFORE_EXIT
            End If
   
    '      ===============================================================================
         Case "ACCR537"
         '==== ปีงบประมาณ ====
         If Not AccValidate_BudgetYear(txtYear222.Text, lblYear222.Caption, True) Then
            mLock.UnlockUI
            If txtYear222.Visible And txtYear222.Enabled Then
               txtYear222.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         '==== สิ้นสุด ณ วันที่ ====
         If Not AccValidate_Date_InBudgetYear(mskDate(16).Text, txtYear222.Text, "สิ้นสุด ณ วันที่ ", False) Then
            mLock.UnlockUI
            mskDate(16).SetFocus
            GoTo BEFORE_EXIT
         End If

            '==== หน่วยงาน ====
         If mskOrg(25).Text <> gConstOrgFormat And mskOrg(26).Text = gConstOrgFormat Then mskOrg(26).Text = mskOrg(25).Text
         If txtOrgName(25).Text <> "" And txtOrgName(26).Text = "" Then txtOrgName(26).Text = txtOrgName(25).Text
            
         If Not AccValidate_Org_FromTo_Ex(mskOrg(25), txtOrgName(25), mskOrg(26), txtOrgName(26), lblOrg222Fr.Caption, lblOrg222Fr.Caption & " (ถึง)", False, False, eERR) Then
                 mLock.UnlockUI
                 If eERR = ERR_TYPE_FROM Then
                    If mskOrg(25).Visible And mskOrg(25).Enabled Then
                       mskOrg(25).SetFocus
                    End If
                 Else
                    If mskOrg(26).Visible And mskOrg(26).Enabled Then
                       mskOrg(26).SetFocus
                    End If
                 End If
                 GoTo BEFORE_EXIT
         End If
         
        '      ===============================================================================
      Case "ACCR538"
         '=== ปีงบประมาณ ===
         If Not AccValidate_BudgetYear(txtYear(22).Text, , True) Then
            mLock.UnlockUI
            If txtYear(22).Visible And txtYear(22).Enabled Then
               txtYear(22).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         '=== รหัสบัญชี ===
         If Not AccValidate_Account_Ex(txtYear(22), txtAccCode(1), txtAccName(1), "รหัสบัญชี", True) Then
            mLock.UnlockUI
            If txtAccCode(1).Visible And txtAccCode(1).Enabled Then
               txtAccCode(1).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
        '=== หน่วยงาน ===
         If mskOrg(27).Text <> gConstOrgFormat And mskOrg(28).Text = gConstOrgFormat Then mskOrg(28).Text = mskOrg(27).Text
         If txtOrgName(27).Text <> "" And txtOrgName(28).Text = "" Then txtOrgName(28).Text = txtOrgName(27).Text
            
         If Not AccValidate_Org_FromTo_Ex(mskOrg(27), txtOrgName(27), mskOrg(28), txtOrgName(28), lblOrg538Fr.Caption, lblOrg538Fr.Caption & " (ถึง)", False, False, eERR) Then
                 mLock.UnlockUI
                 If eERR = ERR_TYPE_FROM Then
                    If mskOrg(27).Visible And mskOrg(27).Enabled Then
                       mskOrg(27).SetFocus
                    End If
                 Else
                    If mskOrg(28).Visible And mskOrg(28).Enabled Then
                       mskOrg(28).SetFocus
                    End If
                 End If
                 GoTo BEFORE_EXIT
        End If
        
        '=== วันที่ลงบัญชี ===
         If Not AccValidate_Date_FromTo_Ex(mskDate(17), mskDate(18), lblDate538Fr.Caption, lblDate538Fr.Caption & " (ถึง)", False, False, , eERR) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If mskDate(17).Visible And mskDate(17).Enabled Then
                  mskDate(17).SetFocus
               End If
            Else
               If mskDate(18).Visible And mskDate(18).Enabled Then
                  mskDate(18).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
         
   End Select
   
   ValidateData_Preview = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Preview")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Preview", gErrhandler.LastErrMsg
End Function

Private Function ProcessReport() As Boolean
   On Error GoTo ErrHandle

   Dim sPeriodFr   As String
   Dim sPeriodTo   As String
   Dim sMonth      As String
   Dim sRenterType As String
   Dim stmp        As String
   Dim sReqStatus As String
   
   ProcessReport = False
   
   Select Case mCurrentReport
      Case "ACCR212"
         If cboRenterType(INDEX_RENTER_TYPE_R212).listindex = 0 Then
            sRenterType = RENTER_TYPE_CODE_A
         ElseIf cboRenterType(INDEX_RENTER_TYPE_R212).listindex = 1 Then
           sRenterType = RENTER_TYPE_CODE_B
         ElseIf cboRenterType(INDEX_RENTER_TYPE_R212).listindex = 2 Then
            sRenterType = RENTER_TYPE_CODE_C
         ElseIf cboRenterType(INDEX_RENTER_TYPE_R212).listindex = 3 Then
            sRenterType = RENTER_TYPE_CODE_D
         End If
      
         Set rpt = New clsRptACCR212
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R212).Text, "BUDGET_YEAR")
         Call rpt.AddParam(txtRenterCode(INDEX_RENTER_CODE_R212).tag, "RENTER_ID")
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R212_F).Text, "ORG_CODE_FROM")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R212_T).Text, "ORG_CODE_TO")
            
         '=============================================================================================
      Case "ACCF224"
         Set rpt = New clsRptACCF224
            
         Dim sCreditorId As String
         Dim sBailType   As String
         Dim sBankType   As String
         sCreditorId = mCreaditor(cboCreditior.listindex).id
            
         Call rpt.AddParam(txtYear(INDEX_YEAR_R224).Text, "BUDGET_YEAR")
         Call rpt.AddParam(sCreditorId, "CREDITOR_ID")
            
         Select Case cboBailType.listindex
            Case 0: sBailType = ""
            Case 1: sBailType = "EQ"  'เงินหลักประกันสู้ราคาขายทอดตลาดเครื่องจักร
            Case 2: sBailType = "PT" 'เงินหลักประกันสู้ราคาขายทอดตลาดพัสดุ
            Case 3: sBailType = "AT"  'เงินหลักประกันสู้ราคาอื่นๆ
            Case 4: sBailType = "CE"  ' เงินหลักประกันสู้ราคาขายทอดคลาดครุภัณฑ์
            Case 5: sBailType = "CB"  'เงินหลักประกันสู้ราคาขายทอดตลาดอาคารสำนักงาน
         End Select
               
         Call rpt.AddParam(sBailType, "BAIL_TYPE")

         '=============================================================================================
      Case "ACCF225"
         Set rpt = New clsRptACCF225
            
         Dim sEmpBbId As String
         Dim sEmpName As String
         sEmpBbId = mArray_cbo(cboEmployeeBail.listindex + 1, COL_EMPLOYEE_BAIL.C_EMP_BB_ID)
         sEmpName = cboEmployeeBail.Text
            
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R225).tag, "ORG_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R225).Text, "BUDGET_YEAR")
         Call rpt.AddParam(sEmpBbId, "EMP_BB_ID")
         Call rpt.AddParam(sEmpName, "EMP_NAME")
            
         '=============================================================================================
      Case "ACCR309"
         Set rpt = New clsRptACCR309
         Call rpt.AddParam(mskOrg(INDEX_ORG_R309).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R309).Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(INDEX_DATE_R309_FROM).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(INDEX_DATE_R309_TO).Text, "TO_DATE")
         Call rpt.AddParam(txtChNoFrom.Text, "FROM_CHEQUE_NO")
         Call rpt.AddParam(txtChNoTo.Text, "TO_CHEQUE_NO")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R309).Text, "BUDGET_YEAR")

         sBankType = GetBankTypeCode(cboBankType(INDEX_BOOK_BANK_TYPE_R309))
         Call rpt.AddParam(cboBankType(INDEX_BOOK_BANK_TYPE_R309).Text, "BOOK_BANK_TYPE_NAME")
         Call rpt.AddParam(sBankType, "BOOK_BANK_TYPE")
         '=============================================================================================
      Case "ACCR313"
         Set rpt = New clsRptACCR313
         Call rpt.AddParam(mskOrg(INDEX_ORG_R313).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R313).Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(INDEX_DATE_R313_FROM).Text, "FROM_DATE")
         Call rpt.AddParam(mskDate(INDEX_DATE_R313_TO).Text, "TO_DATE")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R313).Text, "BUDGET_YEAR")

         '=============================================================================================
      Case "ACCR314"
         Set rpt = New clsRptACCR314
         Call rpt.AddParam(mskOrg(INDEX_ORG_R314).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R314).Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(INDEX_DATE_R314_FROM).Text, "CHECK_DATE")
                        
         '=============================================================================================
      Case "ACCR316"
         Set rpt = New clsRptACCR316
         Call rpt.AddParam(mskOrg(INDEX_ORG_R316).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R316).Text, "ORG_NAME")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R316).Text, "BUDGET_YEAR")
         Call rpt.AddParam(txtNoReq.Text, "JOURNAL_NO")
         Call rpt.AddParam(mskDate(INDEX_DATE_R316_FROM).Text, "JOURNAL_DATE")
         Call rpt.AddParam(mskDate(INDEX_DATE_R316_TO).Text, "JOURNAL_DATE_TO")
 
         sBankType = GetBankTypeCode(cboBankType(INDEX_BOOK_BANK_TYPE_R316))
         Call rpt.AddParam(cboBankType(INDEX_BOOK_BANK_TYPE_R316).Text, "BOOK_BANK_TYPE_NAME")
         Call rpt.AddParam(sBankType, "BOOK_BANK_TYPE")
         '=============================================================================================
      Case "ACCR317", "ACCR318"
         Select Case mCurrentReport
            Case "ACCR317"
               Set rpt = New clsRptACCR317
            Case "ACCR318"
               Set rpt = New clsRptACCR318
         End Select
            
         Call rpt.AddParam(mskOrg(INDEX_ORG_R317).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R317).Text, "ORG_NAME")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R317).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(INDEX_DATE_R317_FROM).Text, "JOURNAL_DATE")
         Call rpt.AddParam(mskDate(INDEX_DATE_R317_TO).Text, "JOURNAL_DATE_TO")
            
         '=============================================================================================
      Case "ACCR319"
         Set rpt = New clsRptACCR319
         Call rpt.AddParam(mskOrg(INDEX_ORG_R319).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R319).Text, "ORG_NAME")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R319).Text, "BUDGET_YEAR")
         Call rpt.AddParam(UnFormat_CardID(txtCardIdAccr320.Text), "CARD_ID")
         Call rpt.AddParam(cboBorrowName.Text, "BORROW_NAME")
         
         If mskDocNoAccr320.Text <> gConstBorrowDocNo Then
            Call rpt.AddParam(mskDocNoAccr320.Text, "DOC_NO")
         Else
            Call rpt.AddParam("", "DOC_NO")
         End If
        
         '=============================================================================================
      Case "ACCR321"
         Set rpt = New clsRptACCR321
         Call rpt.AddParam(mskOrg(INDEX_ORG_R321).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R321).Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(INDEX_DATE_R321_FROM).Text, "FROM_DOC_DATE")
         Call rpt.AddParam(mskDate(INDEX_DATE_R321_TO).Text, "TO_DOC_DATE")

         '=============================================================================================
      Case "ACCR501", "ACCR502", "ACCR504", "ACCR505", "ACCR506", "ACCR507", "ACCR513"
         
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R501), sPeriodFr)
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R501_TO), sPeriodTo)
         
         Select Case mCurrentReport
            Case "ACCR501"
               Set rpt = New clsRptACCR501
            Case "ACCR502"
               Set rpt = New clsRptACCR502
            Case "ACCR504"
               Set rpt = New clsRptACCR504
            Case "ACCR505"
               Set rpt = New clsRptACCR505
            Case "ACCR506"
               Set rpt = New clsRptACCR506
            Case "ACCR507"
               Set rpt = New clsRptACCR507
            Case "ACCR513"
               Set rpt = New clsRptACCR513
         End Select
         
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R501).Text, "BUDGET_YEAR")
         Call rpt.AddParam(sPeriodFr, "SEQ_NO_FR")
         Call rpt.AddParam(cboPeriod(INDEX_PERIOD_R501).Text, "SEQ_NAME_FR")
         Call rpt.AddParam(sPeriodTo, "SEQ_NO_TO")
         Call rpt.AddParam(cboPeriod(INDEX_PERIOD_R501_TO).Text, "SEQ_NAME_TO")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R501).Text, "ORG_CODE")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R501).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R501).Text, "ORG_NAME")

         If mCurrentReport = "ACCR513" Then
            If chkCloseBgFlag(0).value = 1 Then
               Call rpt.AddParam("Y", "CLOSE_BG_FLAG")
            Else
               Call rpt.AddParam("N", "CLOSE_BG_FLAG")
            End If
         End If
         
         sBankType = GetBankTypeCode(cboBankType(INDEX_BOOK_BANK_TYPE_R501))
         Call rpt.AddParam(cboBankType(INDEX_BOOK_BANK_TYPE_R501).Text, "BOOK_BANK_TYPE_NAME")
         Call rpt.AddParam(sBankType, "BOOK_BANK_TYPE")
   '=============================================================================================
   Case "ACCR527", "ACCR528"
         
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R501), sPeriodFr)
         If mCurrentReport = "ACCR527" Then
            Set rpt = New clsRptACCR527
         Else
            Set rpt = New clsRptACCR528
         End If
         
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R501).Text, "BUDGET_YEAR")
         Call rpt.AddParam(sPeriodFr, "SEQ_NO")
         If cboSrhFlag.listindex = 0 Then
               Call rpt.AddParam("1", "SRH_FLAG")
         Else
               Call rpt.AddParam("2", "SRH_FLAG")
         End If
         
         Call rpt.AddParam(cboPeriod(INDEX_PERIOD_R501).Text, "SEQ_NAME")
         Call rpt.AddParam(cboSrhFlag.Text, "SRH_FLAG_NAME")
         If mCurrentReport = "ACCR527" Then
            Call rpt.AddParam(mskOrg(INDEX_ORG_R501).Text, "ORG_CODE_FR")
            Call rpt.AddParam(mskOrg(20).Text, "ORG_CODE_TO")
            Call rpt.AddParam(txtOrgName(INDEX_ORG_R501).Text, "ORG_NAME_FR")
            Call rpt.AddParam(txtOrgName(20).Text, "ORG_NAME_TO")
            
         ElseIf mCurrentReport = "ACCR528" Then
            If cboGroup.listindex = 0 Then
               Call rpt.AddParam("Y", "ORG_CENTER")
            ElseIf cboGroup.listindex = 1 Then
              Call rpt.AddParam("N", "ORG_CENTER")
            End If
         End If
         
        If chkCloseBgFlag(0).value = 1 Then
           Call rpt.AddParam("Y", "CLOSE_BG_FLAG")
        Else
           Call rpt.AddParam("N", "CLOSE_BG_FLAG")
        End If
        
        '================================================================================================
      Case "ACCE520"

         Set rpt = New clsRptACCE520

         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R518).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R518).tag, "ORG_ID")
        Call rpt.AddParam(mskOrg(INDEX_ORG_R518).Text, "ORG_CODE")
        Call rpt.AddParam(txtOrgName(INDEX_ORG_R518).Text, "ORG_NAME")
        If chkCloseBgFlag(2).value Then
           Call rpt.AddParam("Y", "CLOSE_BG_FLAG")
        Else
           Call rpt.AddParam("N", "CLOSE_BG_FLAG")
        End If

      
         '=============================================================================================
      Case "ACCR503"
         Call GetIndexOfCboBudgetMonth(cboMonth(INDEX_MONTH_R503), sMonth)
         
         Set rpt = New clsRptACCR503
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R503).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R503).tag, "ORG_ID")
         Call rpt.AddParam(sMonth, "TB_MM_MONTH")
         Call rpt.AddParam(txtYear(INDEX_MONTHYEAR_R503).Text, "TB_MM_YYYY")
         Call rpt.AddParam(mCArray_Cbo(cboBookBank(INDEX_BOOKBANK_R503).listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID), "BOOK_BANK_ID")
         Call rpt.AddParam(mCArray_Cbo(cboBookBank(INDEX_BOOKBANK_R503).listindex + 1, COL_BOOK_BANK.BOOK_BANK_DESCRIPTION), "BOOK_BANK_NAME")
         Call rpt.AddParam(mCArray_Cbo(cboBookBank(INDEX_BOOKBANK_R503).listindex + 1, COL_BOOK_BANK.BOOK_BANK_TYPE), "BOOK_BANK_TYPE")

         '=============================================================================================
     Case "ACCR508", "ACCR515", "ACCR125", "ACCR310"
         Select Case mCurrentReport
            Case "ACCR508"
               Set rpt = New clsRptACCR508
            Case "ACCR515"
               Set rpt = New clsRptACCR515
            Case "ACCR125"
               Set rpt = New clsRptACCR125
            Case "ACCR310"
               Set rpt = New clsRptACCR310
         End Select
            
         Call rpt.AddParam(txtYear(INDEX_YEAR_R508).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R508).tag, "ORG_ID")
         
         Select Case mCurrentReport
            Case "ACCR508"
               Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
               Call rpt.AddParam(mskOrg(INDEX_ORG_R508).Text, "ORG_CODE")
               Call rpt.AddParam(txtOrgName(INDEX_ORG_R508).Text, "ORG_NAME")
               Call rpt.AddParam(mskDate(INDEX_DATE_R508_FROM).Text, "JOURNAL_DATE_FR")
               Call rpt.AddParam(mskDate(INDEX_DATE_R508_TO).Text, "JOURNAL_DATE_TO")
                  
            Case "ACCR515"
               Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
               Call rpt.AddParam(mskOrg(INDEX_ORG_R508).Text, "ORG_CODE")
               Call rpt.AddParam(txtOrgName(INDEX_ORG_R508).Text, "ORG_NAME")
               Call rpt.AddParam(mskDate(INDEX_DATE_R508_FROM).Text, "JOURNAL_DATE_FR")
               Call rpt.AddParam(mskDate(INDEX_DATE_R508_FROM).Text, "JOURNAL_DATE_TO")
               
            Case "ACCR125"
               
               Select Case cboReqStatus.listindex
                  Case 0: sReqStatus = ""
                  Case 1: sReqStatus = "Y"
                  Case 2: sReqStatus = "N"
               End Select
               
               Call rpt.AddParam(DateDMY2YMD(mskDate(INDEX_DATE_R508_FROM).Text), "DATE_FROM")
               Call rpt.AddParam(DateDMY2YMD(mskDate(INDEX_DATE_R508_TO).Text), "DATE_TO")
               Call rpt.AddParam(sReqStatus, "REQ_STATUS")
               Call rpt.AddParam("125", "SERVICE")
            Case "ACCR310"
               Call rpt.AddParam(txtOrgName(INDEX_ORG_R508).Text, "ORG_NAME")
               Call rpt.AddParam(mskDate(INDEX_DATE_R508_FROM).Text, "FROM_DATE")
               Call rpt.AddParam(mskDate(INDEX_DATE_R508_TO).Text, "TO_DATE")
         End Select
                  
         '=============================================================================================
      Case "ACCR509"
         sRenterType = GetRenterTypeCode(cboRenterType(INDEX_RENTER_TYPE_R509).Text)
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R509), sPeriodFr)
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R509_TO), sPeriodTo)
         
         Set rpt = New clsRptACCR509
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R509).Text, "BUDGET_YEAR")
         
         Call rpt.AddParam(sPeriodFr, "SEQ_NO_FR")
         Call rpt.AddParam(sPeriodTo, "SEQ_NO_TO")
         
         Call rpt.AddParam(cboPeriod(INDEX_PERIOD_R509).Text, "SEQ_NAME")
         Call rpt.AddParam(sRenterType, "RENTER_TYPE")
         Call rpt.AddParam(txtRenterCode(INDEX_RENTER_CODE_R509).tag, "RENTER_ID")
         
         '=============================================================================================
      Case "ACCR510"
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R510), sPeriodFr)
         
         Set rpt = New clsRptACCR510
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R510).Text, "BUDGET_YEAR")
         Call rpt.AddParam(sPeriodFr, "SEQ_NO")
         Call rpt.AddParam(cboPeriod(INDEX_PERIOD_R510).Text, "SEQ_NAME")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R510).Text, "ORG_CODE")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R510).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R510).Text, "ORG_NAME")
         Call rpt.AddParam(cboPassFrom.Text, "PASS_FROM")
         Call rpt.AddParam(txtJournalNo.Text, "JOURNAL_NO")
   
         '=============================================================================================
      Case "ACCR511"
         Dim sRefDocType As String
         Select Case cboRefDocType.listindex
            Case 0: sRefDocType = ""
            Case 1: sRefDocType = "A100"
            Case 2: sRefDocType = "A101"
            Case 3: sRefDocType = "A102"
            Case 4: sRefDocType = "A103"
            Case 5: sRefDocType = "A104"
            Case 6: sRefDocType = "A105"
            Case 7: sRefDocType = "A106"
            Case 8: sRefDocType = "A200"
            Case 9: sRefDocType = "A201"
            Case 10: sRefDocType = "A202"
            Case 11: sRefDocType = "A203"
            Case 12: sRefDocType = "A204"
            Case 13: sRefDocType = "A205"
            Case 14: sRefDocType = "A206"
            Case 15: sRefDocType = "A207"
            Case 16: sRefDocType = "A208"
            Case 17: sRefDocType = "A301"
            Case 18: sRefDocType = "A303"
            Case 19: sRefDocType = "A500"
            Case 20: sRefDocType = "A400"
            Case 21: sRefDocType = "A401"
            Case 22: sRefDocType = "A402"
            Case 23: sRefDocType = "A403"
            Case 24: sRefDocType = "A404"
            Case 25: sRefDocType = "A405"
            Case 26: sRefDocType = "A406"
            Case 27: sRefDocType = "A407"
         End Select
         
         Set rpt = New clsRptACCR511
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R511).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R511).Text, "ORG_CODE")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R511).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R511).Text, "ORG_NAME")
         Call rpt.AddParam(mskDate(INDEX_DATE_R511_FROM).Text, "JOURNAL_DATE_FR")
         Call rpt.AddParam(mskDate(INDEX_DATE_R511_TO).Text, "JOURNAL_DATE_TO")
         Call rpt.AddParam(sRefDocType, "REF_DOC_TYPE")
         Call rpt.AddParam("", "TB_MM_MONTH")
         
         '=============================================================================================
      Case "ACCR512"
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R512), sPeriodFr)
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R512_TO), sPeriodTo)
         
         Set rpt = New clsRptACCR512
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R512).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R512).Text, "ORG_CODE")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R512).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R512).Text, "ORG_NAME")
         Call rpt.AddParam(sPeriodFr, "SEQ_NO_FR")
         Call rpt.AddParam(sPeriodTo, "SEQ_NO_TO")
         Call rpt.AddParam(txtAccCode(0).Text, "ACC_CODE")
         Call rpt.AddParam(txtAccCode(0).tag, "ACC_ID")
         Call rpt.AddParam(txtAccName(0).Text, "ACC_NAME")
         
         If chkCloseBgFlag(1).value = 1 Then
            Call rpt.AddParam("Y", "CLOSE_BG_FLAG")
         Else
            Call rpt.AddParam("N", "CLOSE_BG_FLAG")
         End If
         
         '=============================================================================================
      Case "ACCR514"
         Set rpt = New clsRptACCR514
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R514).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R514).tag, "ORG_ID")
         Call rpt.AddParam(txtSupplierCode.tag, "SUPPLIER_ID")

         '=============================================================================================
      Case "ACCR516", "ACCR517", "ACCR529"
         Dim sClosgBg As String
         Call GetIndexOfCboMonth(cboPeriod(INDEX_PERIOD_R516), sPeriodFr)
         Call GetIndexOfCboBudgetMonth(cboPeriod(INDEX_PERIOD_R516), sMonth)
         
         sClosgBg = "N"
         If chkCloseBg.value = 1 Then
            sClosgBg = "Y"
         End If
         
         Select Case cboReportType.listindex
            Case 0 ' ทุกหน่วยงาน
               stmp = "A"
            Case 1 'รวมของทุกหน่วยงานภูมิภาค
               stmp = "B"
            Case 2 'รวมทุกหน่วยงาน
               stmp = "C"
         End Select
         
         Select Case mCurrentReport
            Case "ACCR516"
               Set rpt = New clsRptACCR516
            Case "ACCR517"
               Set rpt = New clsRptACCR517
            Case "ACCR529"
               Set rpt = New clsRptACCR529
         End Select
         
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R516).Text, "BUDGET_YEAR")
         Call rpt.AddParam(sClosgBg, "CLOSE_BG_FLAG")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R516).Text, "ORG_CODE")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R516).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R516).Text, "ORG_NAME")
         Call rpt.AddParam(sPeriodFr, "SEQ_NO")
         Call rpt.AddParam(stmp, "CON_TYPE")
         Call rpt.AddParam(sMonth, "MONTH")
         Call rpt.AddParam(cboReportType.Text, "TYPE_NAME")
         
         '=============================================================================================
      Case "ACCR518"
         Set rpt = New clsRptACCR518
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R518).Text, "BUDGET_YEAR")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R518).Text, "ORG_CODE")
         Call rpt.AddParam(mskOrg(INDEX_ORG_R518).tag, "ORG_ID")
         Call rpt.AddParam(txtOrgName(INDEX_ORG_R518).Text, "ORG_NAME")
   
         '=============================================================================================
      Case "ACCR519"
         Set rpt = New clsRptACCR519
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R519).Text, "BUDGET_YEAR")
      
         '=============================================================================================
      Case "ACCR520"
         If OptAfter.value Then
            stmp = "A"
         ElseIf OptBefore.value Then
            stmp = "B"
         End If
        
         Select Case txtReportCode.tag
            Case "A"
               Set rpt = New clsRptACCR520
               
            Case "B"
               Set rpt = New clsRptACCR521
               
         End Select
         
         Call rpt.AddParam(txtReportName.Text, "TITLE_NAME")
         Call rpt.AddParam(txtReportCode.Text, "SCREEN_ID")
         Call rpt.AddParam(txtReportCode.Text, "REPORT_CODE")
         Call rpt.AddParam(stmp, "SUM_FLAG")
         Call rpt.AddParam(txtYear(INDEX_YEAR_R520).Text, "BUDGET_YEAR")
         
           '=============================================================================================
     Case "ACCR522"
         
         Dim sYyyyMmFr As String
         
         Call GetIndexOfCboMonth(cboPeriod(1), sPeriodFr)
         Set rpt = New clsRptACCR522

         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(4).Text, "BUDGET_YEAR")
                 
         If (sPeriodFr = "01" Or sPeriodFr = "02" Or sPeriodFr = "03") Then
            sYyyyMmFr = CStr((CInt(txtYear(4).Text) - 544) & (CInt(sPeriodFr) + 9))
         Else
            sYyyyMmFr = CStr((CInt(txtYear(4).Text) - 543) & "0" & (CInt(sPeriodFr) - 3))
         End If
        
         Call rpt.AddParam(sYyyyMmFr, "YEAR_MONTH_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(21).Text), "ORG_CODE_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(22).Text), "ORG_CODE_TO")
         Call rpt.AddParam(txtOrgName(21).Text, "ORG_NAME_FR")
         Call rpt.AddParam(txtOrgName(22).Text, "ORG_NAME_TO")
         
         If (sPeriodFr = "01" Or sPeriodFr = "02" Or sPeriodFr = "03") Then
            sYyyyMmFr = cboPeriod(1).Text & "  " & (CInt(txtYear(4).Text) - 1)
         Else
            sYyyyMmFr = cboPeriod(1).Text & "  " & txtYear(4).Text
         End If
         
         Call rpt.AddParam(sYyyyMmFr, "YM_FR_NAME")
                 
        Case "ACCR131"
         Set rpt = New clsRptACCR131
         Call rpt.AddParam(Trim$(txtYear(21).Text), "BUDGET_YEAR")
         Call rpt.AddParam(mClsExpense.EXP_ID(cboExpName.listindex), "EXP_ID")
         Call rpt.AddParam(mClsExpense.EXP_CODE(cboExpName.listindex), "EXP_CODE")
         Call rpt.AddParam(mClsExpense.EXP_NAME(cboExpName.listindex), "EXP_NAME")
         Call rpt.AddParam(Unformat_Org(mskOrg(23).Text), "ORG_CODE_FR")
         Call rpt.AddParam(txtOrgName(23).Text, "ORG_NAME_FR")
         Call rpt.AddParam(Unformat_Org(mskOrg(24).Text), "ORG_CODE_TO")
         Call rpt.AddParam(DateDMY2YMD(mskDate(15).Text), "MAX_DATE")
   
   
      '====================================================================================
      Case "ACCR537"
         
         Set rpt = New clsRptACCR537
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(Trim$(txtYear222.Text), "BUDGET_YEAR")
         Call rpt.AddParam(mskDate(16).Text, "END_DATE")
         Call rpt.AddParam(mskOrg(25).Text, "ORG_CODE_FR")
         Call rpt.AddParam(txtOrgName(25).Text, "ORG_NAME_FR")
         Call rpt.AddParam(mskOrg(26).Text, "ORG_CODE_TO")
         Call rpt.AddParam(cboDataGroup.listindex, "DATA_GROUP")
         Call rpt.AddParam(cboDataGroup.Text, "DATA_GROUP_NAME")
         
            '=============================================================================================
      Case "ACCR538"
         Set rpt = New clsRptACCR538
         Call rpt.AddParam(mCurrentReport, "SCREEN_ID")
         Call rpt.AddParam(txtYear(22).Text, "BUDGET_YEAR")
         Call rpt.AddParam(txtAccCode(1).Text, "ACC_CODE")
         Call rpt.AddParam(txtAccCode(1).tag, "ACC_ID")
         Call rpt.AddParam(txtAccName(1).Text, "ACC_NAME")
         Call rpt.AddParam(mskOrg(27).Text, "ORG_CODE_FR")
         Call rpt.AddParam(txtOrgName(27).Text, "ORG_NAME_FR")
         Call rpt.AddParam(mskOrg(28).Text, "ORG_CODE_TO")
         Call rpt.AddParam(mskDate(17).Text, "DATE_FR")
         Call rpt.AddParam(mskDate(18).Text, "DATE_TO")
            
   End Select
   
   ProcessReport = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function

Private Sub cboBorrowName_Change()
On Error GoTo ErrHandle
   
   Dim strTmp As String
  
   strTmp = cboBorrowName.CardID
   txtCardIdAccr320.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowName_Click()
On Error GoTo ErrHandle
   
   Dim strTmp As String
   
   strTmp = cboBorrowName.CardID
   txtCardIdAccr320.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Change(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case INDEX_MONTH_R503
         Call DefaultYear(txtYear(INDEX_YEAR_R503), cboMonth(INDEX_MONTH_R503), txtYear(INDEX_MONTHYEAR_R503))
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboMonth_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case INDEX_MONTH_R503
         Call DefaultYear(txtYear(INDEX_YEAR_R503), cboMonth(INDEX_MONTH_R503), txtYear(INDEX_MONTHYEAR_R503))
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

Private Sub cboRenterType_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case INDEX_RENTER_TYPE_R509
         txtRenterCode(INDEX_RENTER_CODE_R509).Text = ""
         If cboRenterType(INDEX_RENTER_TYPE_R509).listindex = 4 Then 'ทั้งหมด
            txtRenterCode(INDEX_RENTER_CODE_R509).Locked = True
            cmdRenter(INDEX_RENTER_CODE_R509).Enabled = False
         Else
            txtRenterCode(INDEX_RENTER_CODE_R509).Locked = False
            cmdRenter(INDEX_RENTER_CODE_R509).Enabled = True
         End If
         
      Case INDEX_RENTER_TYPE_R212
         txtRenterCode(INDEX_RENTER_CODE_R212).Text = ""
         If cboRenterType(INDEX_RENTER_TYPE_R212).listindex = 4 Then 'ทั้งหมด
            txtRenterCode(INDEX_RENTER_CODE_R212).Locked = True
            cmdRenter(INDEX_RENTER_CODE_R212).Enabled = False
         Else
            txtRenterCode(INDEX_RENTER_CODE_R212).Locked = False
            cmdRenter(INDEX_RENTER_CODE_R212).Enabled = True
         End If
   
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboReportType_Click()
On Error GoTo ErrHandle

   Select Case cboReportType.listindex
      Case 0 ' ทุกหน่วยงาน
         mskOrg(INDEX_ORG_R516).Enabled = True
         cmdOrg(INDEX_ORG_R516).Enabled = True
         lblOrg516.ForeColor = CONST_TEXT_BLUE
         
      Case 1 'รวมของทุกหน่วยงานภูมิภาค
         mskOrg(INDEX_ORG_R516).Text = gConstOrgFormat
         mskOrg(INDEX_ORG_R516).tag = ""
         txtOrgName(INDEX_ORG_R516).Text = ""
         mskOrg(INDEX_ORG_R516).Enabled = False
         cmdOrg(INDEX_ORG_R516).Enabled = False
         lblOrg516.ForeColor = CONST_TEXT_BLACK
         
      Case 2 'รวมทุกหน่วยงาน
         mskOrg(INDEX_ORG_R516).Text = gConstOrgFormat
         mskOrg(INDEX_ORG_R516).tag = ""
         txtOrgName(INDEX_ORG_R516).Text = ""
         mskOrg(INDEX_ORG_R516).Enabled = False
         cmdOrg(INDEX_ORG_R516).Enabled = False
         lblOrg516.ForeColor = CONST_TEXT_BLACK
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboReportType_Click")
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
      txtToFile.Text = gAppPathReport & mCurrentReport & ".csv" 'mCurrentReport & ".csv"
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

Private Sub cmdAcc_Click(Index As Integer)
On Error GoTo ErrHandle

   Dim frm As frmACCS522
   Dim indexYear As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Index = 0 Then
        indexYear = INDEX_YEAR_R512
   Else
        indexYear = 22
   End If
   
   If Not AccValidate_Lengh(txtYear(indexYear).Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      If txtYear(indexYear).Visible And txtYear(indexYear).Enabled Then
         txtYear(indexYear).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   Set frm = New frmACCS522
   frm.BUDGET_YEAR = txtYear(indexYear).Text
   frm.gSRH_FLAG = "Y"
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtAccCode(Index).Text = frm.gAcc_code
      txtAccName(Index).Text = frm.gAcc_name
      txtAccCode(Index).tag = frm.gAcc_id
   End If

   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAcc_Click")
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

Private Sub cmdExportFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Key As String
   Dim sFileName As String
   Dim mArray As CgrdArray
   Dim stBgYear As Integer
   Dim ColumnName(0 To ECOL.C_COUNT) As String

   Key = treeReport.SelectedItem.Key
   
   If Key = "ACCR131" Then
        stBgYear = CInt(txtYear(21).Text)
   Else
        stBgYear = CInt(txtYear(INDEX_YEAR_R518).Text)
   End If
   
   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If

   If chkToFile.value Then
         If Not ValidateFileName(txtToFile.Text) Then
            mLock.UnlockUI
            If txtToFile.Visible And txtToFile.Enabled Then
               txtToFile.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   Else
         Call GetResMsg(0, GetMsg(Missing_Data, " ที่อยู่ไฟล์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         chkToFile.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   sFileName = Trim$(txtToFile.Text)
   
   If Key = "ACCR131" Then
        frmPreview.mSVSP.SaveFile = True
        frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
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
        
   Else 'Report EF19
        If Not LstACCE520(mArray) Then
           GoTo BEFORE_EXIT
        End If
           
        ColumnName(ECOL.C_ACC_CODE) = "รหัสบัญชี"
        ColumnName(ECOL.C_ACC_NAME) = "ชื่อบัญชี"
        ColumnName(ECOL.C_BEFORE_DR_AMT) = "ยอดยกมา ด้าน Dr."
        ColumnName(ECOL.C_BEFORE_CR_AMT) = "ยอดยกมา ด้าน Cr."
        ColumnName(ECOL.C_OCTOBER_DR_AMT) = "Dr. ตุลาคม     " & stBgYear
        ColumnName(ECOL.C_OCTOBER_CR_AMT) = "Cr. ตุลาคม     " & stBgYear
        ColumnName(ECOL.C_NOVEMBER_DR_AMT) = "Dr. พฤศจิกายน     " & stBgYear
        ColumnName(ECOL.C_NOVEMBER_CR_AMT) = "Cr. พฤศจิกายน     " & stBgYear
        ColumnName(ECOL.C_DECEMBER_DR_AMT) = "Dr. ธันวาคม     " & stBgYear
        ColumnName(ECOL.C_DECEMBER_CR_AMT) = "Cr. ธันวาคม     " & stBgYear
        ColumnName(ECOL.C_JANUARY_DR_AMT) = "Dr. มกราคม " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_JANUARY_CR_AMT) = "Cr. มกราคม " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_FEBUARY_DR_AMT) = "Dr. กุมภาพันธ์ " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_FEBUARY_CR_AMT) = "Cr. กุมภาพันธ์ " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_MARCH_DR_AMT) = "Dr. มีนาคม   " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_MARCH_CR_AMT) = "Cr. มีนาคม   " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_APRIL_DR_AMT) = "Dr. เมษายน  " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_APRIL_CR_AMT) = "Cr. เมษายน  " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_MAY_DR_AMT) = "Dr. พฤษภาคม   " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_MAY_CR_AMT) = "Cr. พฤษภาคม   " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_JUNE_DR_AMT) = "Dr. มิถุนายน  " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_JUNE_CR_AMT) = "Cr. มิถุนายน  " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_JULY_DR_AMT) = "Dr. กรกฎาคม  " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_JULY_CR_AMT) = "Cr. กรกฎาคม  " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_AUGUST_DR_AMT) = "Dr. สิงหาคม   " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_AUGUST_CR_AMT) = "Cr. สิงหาคม   " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_SEPTEMBER_DR_AMT) = "Dr. กันยายน    " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_SEPTEMBER_CR_AMT) = "Cr. กันยายน    " & txtYear(INDEX_YEAR_R518).Text
        ColumnName(ECOL.C_AFTER_DR_AMT) = "ยอดสะสม ด้าน Dr."
        ColumnName(ECOL.C_AFTER_CR_AMT) = "ยอดสะสม ด้าน Cr."
        
        ColumnName(ECOL.C_CLOSE_DR_AMT) = "ยอดหลังปิดบัญชีสิ้นปี (ไม่รวมยอดยกมา) Dr."
        ColumnName(ECOL.C_CLOSE_CR_AMT) = "ยอดหลังปิดบัญชีสิ้นปี (ไม่รวมยอดยกมา) Cr."
        ColumnName(ECOL.C_AFTER_LAST_DR) = "ยอดสะสมหลังปิดบัญชีสิ้นปี (รวมยอดยกมา) ด้าน Dr."
        ColumnName(ECOL.C_AFTER_LAST_CR) = "ยอดสะสมหลังปิดบัญชีสิ้นปี (รวมยอดยกมา) ด้าน Cr."
        
        If Not ExportFile.ExportFile(sFileName, ColumnName, mArray) Then GoTo BEFORE_EXIT
        MsgBox "นำลงไฟล์ข้อมูลแบบละเอียดเรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExportFile_Click")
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
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
'   If Not OnCmdOrgClick(mskOrg(Index), txtOrgName(Index)) Then
'      GoTo BEFORE_EXIT
'   End If

   If (mCurrentReport = "ACCR527" Or mCurrentReport = "ACCR522") Then
         If Not OnCmdOrgClick(mskOrg(Index), txtOrgName(Index), cls, ORG_POLL) Then
               GoTo BEFORE_EXIT
         End If
   Else
         If Not OnCmdOrgClick(mskOrg(Index), txtOrgName(Index), cls) Then
            GoTo BEFORE_EXIT
         End If
   End If

   If Index = INDEX_ORG_R501 Then
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R501), cls.ORG_CENTER)
   End If
   
   If Index = INDEX_ORG_R503 Then
      If Not LoadCboBookBank(cboBookBank(INDEX_BOOKBANK_R503), mCArray_Cbo, "", mskOrg(INDEX_ORG_R503).tag, False, False) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Index = INDEX_ORG_R224 Then
      If Not LoadCboSelectCreditorName(cboCreditior, mCreaditor, mskOrg(INDEX_ORG_R224).tag, False) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Index = INDEX_ORG_R225 Then
      If Not LoadCboSelectEmployeeBail(cboEmployeeBail, mskOrg(INDEX_ORG_R225).tag, mArray_cbo, False, False) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Index = INDEX_ORG_R309 Then
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R309), cls.ORG_CENTER)
   End If
   
   If Index = INDEX_ORG_R316 Then
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R316), cls.ORG_CENTER)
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

   If Not ValidateData_Preview Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Not ValidateFileName(txtToFile.Text) Then
         mLock.UnlockUI
         If txtToFile.Visible And txtToFile.Enabled Then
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
   Set rpt.VSPrinter = frmPreview.mSVSP
'#############  Preview report  ################
  
      If Not rpt.Previews(mErrCode) Then
         If mErrCode <> RET_OK Then
            GoTo BEFORE_EXIT
         End If
      End If
'############# show report  ################
 If mCurrentReport <> "ACCE520" Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
ElseIf mCurrentReport = "ACCE520" And chkToFile.value Then
    MsgBox "นำลงไฟล์ข้อมูลแบบละเอียดเรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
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
      If Not ValidateFileName(txtToFile.Text) Then
         mLock.UnlockUI
         If txtToFile.Visible And txtToFile.Enabled Then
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
   
   flagPrint = True
   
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

Private Sub cmdRenter_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case INDEX_RENTER_CODE_R509
         If Not OnCmdRenterClick(txtRenterCode(INDEX_RENTER_CODE_R509), txtRenterName(INDEX_RENTER_CODE_R509), cboRenterType(INDEX_RENTER_TYPE_R509)) Then
            GoTo BEFORE_EXIT
         End If
   Case INDEX_RENTER_CODE_R212
         If Not OnCmdRenterClick(txtRenterCode(INDEX_RENTER_CODE_R212), txtRenterName(INDEX_RENTER_CODE_R212), cboRenterType(INDEX_RENTER_TYPE_R212)) Then
            GoTo BEFORE_EXIT
         End If
   
   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sPrintFormat As String
   If Not OnCmdReportClick(txtReportCode, txtReportName, sPrintFormat) Then
      GoTo BEFORE_EXIT
   End If
   
   txtReportCode.tag = sPrintFormat

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS142
   Set frm = New frmACCS142
   
   If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R514), txtOrgName(INDEX_ORG_R514), "หน่วยงาน", True) Then
      mLock.UnlockUI
      If mskOrg(INDEX_ORG_R514).Visible And mskOrg(INDEX_ORG_R514).Enabled Then
         mskOrg(INDEX_ORG_R514).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   frm.g_Org_ID = mskOrg(INDEX_ORG_R514).tag
   Load frm
   frm.Show vbModal

   If frm.P_SELECTED Then
      txtSupplierCode.Text = frm.P_SUPPLIER_CODE
      txtSupplierCode.tag = frm.P_SUPPLIER_ID
      txtSupplierName.Text = frm.P_SUPPLIER_NAME
      mLock.UnlockUI
      If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
         txtSupplierCode.SetFocus
      End If
   End If
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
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

Private Sub MskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   mskOrg(Index).tag = ""
   txtOrgName(Index).Text = ""

   Select Case Index
      Case INDEX_ORG_R501
         cboBankType(INDEX_BOOK_BANK_TYPE_R501).Clear
      Case INDEX_ORG_R503
         cboBookBank(INDEX_BOOKBANK_R503).Clear
      Case INDEX_ORG_R309
         cboBankType(INDEX_BOOK_BANK_TYPE_R309).Clear
      Case INDEX_ORG_R316
         cboBankType(INDEX_BOOK_BANK_TYPE_R316).Clear
      Case INDEX_ORG_R319
         cboBorrowName.Clear
         txtCardIdAccr320.Text = gConstCardIDFormat
         mskDocNoAccr320.Text = gConstBorrowDocNo
      Case INDEX_ORG_R224
         ReDim mCreaditor(0) As CreditorType
         cboCreditior.Clear
       Case INDEX_ORG_R225
         Set mArray_cbo = New CgrdArray
         cboEmployeeBail.Clear
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg_GotFocus(Index As Integer)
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

Private Sub MskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If (mCurrentReport = "ACCR527" Or mCurrentReport = "ACCR522") Then
         If Not GetOrg_Acc(cls, mskOrg(Index), ORG_POLL) Then GoTo BEFORE_EXIT
   Else
         If Not GetOrg_Acc(cls, mskOrg(Index)) Then GoTo BEFORE_EXIT
   End If
   
   mskOrg(Index).Text = cls.ORG_FULLCODE
   mskOrg(Index).tag = cls.ORG_ID
   txtOrgName(Index).Text = cls.ORG_NAME
   
   Select Case Index
         Case INDEX_ORG_R501
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R501), cls.ORG_CENTER)

      Case INDEX_ORG_R503
            If Not LoadCboBookBank(cboBookBank(INDEX_BOOKBANK_R503), mCArray_Cbo, "", mskOrg(INDEX_ORG_R503).tag, False, False) Then
               GoTo BEFORE_EXIT
            End If

         Case INDEX_ORG_R309
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R309), cls.ORG_CENTER)

         Case INDEX_ORG_R316
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R316), cls.ORG_CENTER)

      Case INDEX_ORG_R319
            Call LstOfficerComboSelect(cboBorrowName, cls.ORG_ID)
            txtCardIdAccr320.Text = gConstCardIDFormat
            mskDocNoAccr320.Text = gConstBorrowDocNo
            
      Case INDEX_ORG_R224
            If Not LoadCboSelectCreditorName(cboCreditior, mCreaditor, cls.ORG_ID, False) Then
               GoTo BEFORE_EXIT
            End If
            
      Case INDEX_ORG_R225
            If Not LoadCboEmployeeBail(cboEmployeeBail, cls.ORG_ID, mArray_cbo, False, False) Then
               GoTo BEFORE_EXIT
            End If
            
   End Select
  
BEFORE_EXIT:
   Set cls = Nothing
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

Private Sub treeReport_Click()
   On Error GoTo ErrHandle
   
   Dim Key As String
   Dim i   As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Key = treeReport.SelectedItem.Key
   mCurrentReport = treeReport.SelectedItem.Key
   
   For i = 0 To FrameCondition.count - 1
      FrameCondition(i).Visible = False
   Next i
   
   If Not Key = "ACCS523" Then
      lblReport.Caption = treeReport.SelectedItem & " (" & Key & ")"
      FlagSelectRpt = True
      cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
      cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
      chkToFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
      chkToFile.value = vbUnchecked
      txtToFile.Locked = True
      txtToFile.Text = ""
      cmdToFile.Enabled = False
      cmdExportFile.Visible = False
   End If
   
   cmdPreview.Caption = "ตัวอย่างก่อนพิมพ์"
   lblPaperSize.Caption = "ขนาดกระดาษ A4"
   
   Select Case Key
   
      Case "ACCS523"
         lblReport.Caption = ""
         FlagSelectRpt = False
         cmdPrint.Enabled = False
         cmdPreview.Enabled = False
         chkToFile.Enabled = False
         chkToFile.value = vbUnchecked
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         cmdExportFile.Visible = False
    
         '====================================================================================
      Case "ACCR212"
         FrameCondition(16).Visible = True
                  
         txtYear(INDEX_YEAR_R212).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R212_F).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R212_F).tag = gUser.ORG_ID
         
         mskOrg(INDEX_ORG_R212_T).Text = gConstOrgFormat
         mskOrg(INDEX_ORG_R212_T).tag = ""
         
         txtOrgName(INDEX_ORG_R212_F).Text = gUser.ORG_NAME
         txtOrgName(INDEX_ORG_R212_T).Text = ""
         
         cboRenterType(INDEX_RENTER_TYPE_R212).listindex = 4
         txtRenterCode(INDEX_RENTER_CODE_R212).Text = ""
         
         If txtYear(INDEX_YEAR_R212).Visible And txtYear(INDEX_YEAR_R212).Enabled Then
            txtYear(INDEX_YEAR_R212).SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCF224"
         FrameCondition(20).Visible = True
                  
         txtYear(INDEX_YEAR_R224).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R224).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R224).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R224).Text = gUser.ORG_NAME
         
         If Not LoadCboSelectCreditorName(cboCreditior, mCreaditor, gUser.ORG_ID, False) Then
            GoTo BEFORE_EXIT
         End If
         
         If txtYear(INDEX_YEAR_R224).Visible And txtYear(INDEX_YEAR_R224).Enabled Then
            txtYear(INDEX_YEAR_R224).SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '===================================================================================
      Case "ACCF225"
         FrameCondition(21).Visible = True
                  
         txtYear(INDEX_YEAR_R225).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R225).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R225).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R225).Text = gUser.ORG_NAME
         
         If Not LoadCboEmployeeBail(cboEmployeeBail, gUser.ORG_ID, mArray_cbo, False, False) Then
            GoTo BEFORE_EXIT
         End If
                  
         If txtYear(INDEX_YEAR_R225).Visible And txtYear(INDEX_YEAR_R225).Enabled Then
            txtYear(INDEX_YEAR_R225).SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR309"
         FrameCondition(12).Visible = True
      
         mskOrg(INDEX_ORG_R309).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R309).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R309).Text = gUser.ORG_NAME
         txtYear(INDEX_YEAR_R309).Text = gUser.Default_Budget_Year
            
         If txtYear(INDEX_YEAR_R309).Visible And txtYear(INDEX_YEAR_R309).Enabled Then
            txtYear(INDEX_YEAR_R309).SetFocus
         End If
         
         mskDate(INDEX_DATE_R309_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R309_TO).Text = gConstMskDate
         txtChNoFrom.Text = ""
         txtChNoFrom.MaxLength = 10
         txtChNoTo.Text = ""
         txtChNoTo.MaxLength = 10
         
         cboBankType(INDEX_BOOK_BANK_TYPE_R309).listindex = -1
         If Key = "ACCR309" Then
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R309), gUser.ORG_CENTER)
            cboBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = True
            lblBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = True
         Else
            cboBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = False
            lblBankType(INDEX_BOOK_BANK_TYPE_R309).Visible = False
         End If

         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '=================================================================================
      Case "ACCR313"
         FrameCondition(15).Visible = True

         txtYear(INDEX_YEAR_R313).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R313).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R313).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R313).Text = gUser.ORG_NAME

         If txtYear(INDEX_YEAR_R313).Visible And txtYear(INDEX_YEAR_R316).Enabled Then
            txtYear(INDEX_YEAR_R313).SetFocus
         End If
         
         mskDate(INDEX_DATE_R313_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R313_TO).Text = gConstMskDate

         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)

         '====================================================================================
      Case "ACCR314"
         FrameCondition(19).Visible = True

         mskOrg(INDEX_ORG_R314).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R314).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R314).Text = gUser.ORG_NAME

         mskDate(INDEX_DATE_R314_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R314_FROM).SetFocus

         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)

         '====================================================================================
      Case "ACCR316"
         FrameCondition(13).Visible = True
      
         mskOrg(INDEX_ORG_R316).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R316).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R316).Text = gUser.ORG_NAME
         txtYear(INDEX_YEAR_R316).Text = gUser.Default_Budget_Year
         
         If txtYear(INDEX_YEAR_R316).Visible And txtYear(INDEX_YEAR_R316).Enabled Then
            txtYear(INDEX_YEAR_R316).SetFocus
         End If
         
         mskDate(INDEX_DATE_R316_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R316_TO).Text = gConstMskDate
         txtNoReq.Text = ""

         cboBankType(INDEX_BOOK_BANK_TYPE_R316).listindex = -1
         If Key = "ACCR316" Then
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R316), gUser.ORG_CENTER)
            cboBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = True
            lblBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = True
         Else
            cboBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = False
            lblBankType(INDEX_BOOK_BANK_TYPE_R316).Visible = False
         End If

         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)

         '====================================================================================
      Case "ACCR317", "ACCR318"
         FrameCondition(14).Visible = True
      
         mskOrg(INDEX_ORG_R317).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R317).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R317).Text = gUser.ORG_NAME
         txtYear(INDEX_YEAR_R317).Text = gUser.Default_Budget_Year
         
         If txtYear(INDEX_YEAR_R317).Visible And txtYear(INDEX_YEAR_R317).Enabled Then
            txtYear(INDEX_YEAR_R317).SetFocus
         End If
            
         Select Case Key
            Case "ACCR317"
               lbDateName.Caption = "วันที่จ่ายเงิน"
            Case "ACCR318"
               lbDateName.Caption = "วันที่รับเงิน"
         End Select
            
         mskDate(INDEX_DATE_R317_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R317_TO).Text = gConstMskDate
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)

         '====================================================================================
      Case "ACCR319"
         FrameCondition(17).Visible = True
            
         txtYear(INDEX_YEAR_R319).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R319).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R319).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R319).Text = gUser.ORG_NAME
         mskDocNoAccr320.Text = gConstBorrowDocNo
           
         Call LstOfficerComboSelect(cboBorrowName, gUser.ORG_ID)
        
         If txtYear(INDEX_YEAR_R319).Visible And txtYear(INDEX_YEAR_R319).Enabled Then
            txtYear(INDEX_YEAR_R319).SetFocus
         End If
      
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
            
         '====================================================================================
      Case "ACCR321"
         FrameCondition(18).Visible = True

         mskOrg(INDEX_ORG_R321).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R321).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R321).Text = gUser.ORG_NAME

         mskDate(INDEX_DATE_R321_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R321_TO).Text = gConstMskDate
         mskDate(INDEX_DATE_R321_FROM).SetFocus
                        
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR501", "ACCR502", "ACCR504", "ACCR505", "ACCR506", "ACCR507", "ACCR513"
         FrameCondition(0).Visible = True
         FrameCondition(0).height = 2295
         
         lblGroup.Visible = False
         cboGroup.Visible = False
         lblPeriod(1).Visible = True
         cboPeriod(5).Visible = True
         lblConOrgFr.Caption = "หน่วยงาน"
         lblConOrgFr.Visible = True
         mskOrg(0).Visible = True
         cmdOrg(0).Visible = True
         txtOrgName(0).Visible = True
         lblConOrgTo.Visible = False
         mskOrg(20).Visible = False
         cmdOrg(20).Visible = False
         txtOrgName(20).Visible = False
         lblSthFlag.Visible = False
         cboSrhFlag.Visible = False
         txtYear(INDEX_YEAR_R501).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R501).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R501).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R501).Text = gUser.ORG_NAME
         cboPeriod(INDEX_PERIOD_R501).listindex = -1
         cboPeriod(INDEX_PERIOD_R501_TO).listindex = -1
         
         If Key = "ACCR513" Then
            chkCloseBgFlag(0).Visible = True
            chkCloseBgFlag(0).value = 0
         Else
            chkCloseBgFlag(0).Visible = False
         End If

         cboBankType(INDEX_BOOK_BANK_TYPE_R501).listindex = -1
         If Key = "ACCR501" Or Key = "ACCR502" Then
            Call LoadCboBankType(cboBankType(INDEX_BOOK_BANK_TYPE_R501), gUser.ORG_CENTER)
            cboBankType(INDEX_BOOK_BANK_TYPE_R501).Visible = True
            lblBankType(INDEX_BOOK_BANK_TYPE_R501).Visible = True
         Else
            cboBankType(INDEX_BOOK_BANK_TYPE_R501).Visible = False
            lblBankType(INDEX_BOOK_BANK_TYPE_R501).Visible = False
         End If

         If txtYear(INDEX_YEAR_R501).Visible And txtYear(INDEX_YEAR_R501).Enabled Then
            txtYear(INDEX_YEAR_R501).SetFocus
         End If
                  
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)

         '====================================================================================
      Case "ACCE520"
         FrameCondition(7).Visible = True
         mskOrg(INDEX_ORG_R518).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R518).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R518).Text = gUser.ORG_NAME
         txtYear(INDEX_YEAR_R518).Text = gUser.Default_Budget_Year
         
         If txtYear(INDEX_YEAR_R518).Visible And txtYear(INDEX_YEAR_R518).Enabled Then
            txtYear(INDEX_YEAR_R518).SetFocus
         End If
             
         chkCloseBgFlag(2).Visible = True
         cmdExportFile.Visible = False
         cmdPrint.Visible = False
         cmdPreview.Visible = True
         cmdPreview.Caption = "นำลงไฟล์"
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
                  
       '====================================================================================
      Case "ACCR527", "ACCR528"
         FrameCondition(0).Visible = True
         FrameCondition(0).height = 2475
         
         If Key = "ACCR527" Then
            lblPeriod(1).Visible = False
            cboPeriod(5).Visible = False
            lblConOrgFr.Visible = True
            lblConOrgFr.Caption = "ศูนย์ฯ ต้นสังกัด"
            lblConOrgTo.Visible = True
            mskOrg(0).Visible = True
            cmdOrg(0).Visible = True
            txtOrgName(0).Visible = True
            mskOrg(20).Visible = True
            cmdOrg(20).Visible = True
            txtOrgName(20).Visible = True
            lblSthFlag.Visible = True
            lblSthFlag.Top = 1830
            cboSrhFlag.Visible = True
            cboSrhFlag.Top = 1770
            lblGroup.Visible = False
            cboGroup.Visible = False
            
            
            txtYear(INDEX_YEAR_R501).Text = gUser.Default_Budget_Year
            mskOrg(INDEX_ORG_R501).Text = Format_Org(gUser.ORG_FULLCODE)
            mskOrg(20).Text = gConstOrgFormat
            mskOrg(INDEX_ORG_R501).tag = gUser.ORG_ID
            txtOrgName(INDEX_ORG_R501).Text = gUser.ORG_NAME
            cboPeriod(INDEX_PERIOD_R501).listindex = -1
            cboSrhFlag.listindex = 0
            chkCloseBgFlag(0).Visible = True
            chkCloseBgFlag(0).value = 0
            
         ElseIf Key = "ACCR528" Then
         
            lblPeriod(1).Visible = False
            cboPeriod(5).Visible = False
            lblConOrgFr.Visible = False
            lblConOrgTo.Visible = False
            mskOrg(0).Visible = False
            cmdOrg(0).Visible = False
            txtOrgName(0).Visible = False
            mskOrg(20).Visible = False
            cmdOrg(20).Visible = False
            txtOrgName(20).Visible = False
            lblSthFlag.Visible = True
             lblSthFlag.Top = 1400
            cboSrhFlag.Visible = True
            cboSrhFlag.Top = 1350
            lblGroup.Visible = True
            cboGroup.Visible = True
            cboGroup.listindex = 0
            cboPeriod(INDEX_PERIOD_R501).listindex = -1
            cboSrhFlag.listindex = 0
            chkCloseBgFlag(0).Visible = True
            chkCloseBgFlag(0).value = 0
            txtYear(INDEX_YEAR_R501).Text = gUser.Default_Budget_Year
         
         End If
                  
         If txtYear(INDEX_YEAR_R501).Visible And txtYear(INDEX_YEAR_R501).Enabled Then
            txtYear(INDEX_YEAR_R501).SetFocus
         End If
                
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR503"
         FrameCondition(1).Visible = True
         
         txtYear(INDEX_YEAR_R503).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R503).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R503).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R503).Text = gUser.ORG_NAME
         
         Call LoadCboBookBank(cboBookBank(INDEX_BOOKBANK_R503), mCArray_Cbo, "", mskOrg(INDEX_ORG_R503).tag, False, False)
         
         cboBookBank(INDEX_BOOKBANK_R503).listindex = -1
         cboMonth(INDEX_MONTH_R503).listindex = -1
         txtYear(INDEX_MONTHYEAR_R503).Text = ""
         
         If txtYear(INDEX_YEAR_R503).Visible And txtYear(INDEX_YEAR_R503).Enabled Then
            txtYear(INDEX_YEAR_R503).SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
    Case "ACCR508", "ACCR515", "ACCR125", "ACCR310"
         FrameCondition(2).Visible = True
         
         txtYear(INDEX_YEAR_R508).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R508).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R508).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R508).Text = gUser.ORG_NAME
         mskDate(INDEX_DATE_R508_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R508_TO).Text = gConstMskDate
         If Key = "ACCR125" Then
            cboReqStatus.Visible = True
            cboReqStatus.listindex = 0
            labReqStatus.Visible = True
         Else
            cboReqStatus.Visible = False
            labReqStatus.Visible = False
         End If
         
         If txtYear(INDEX_YEAR_R508).Visible And txtYear(INDEX_YEAR_R508).Enabled Then
            txtYear(INDEX_YEAR_R508).SetFocus
         End If
         
         If Key = "ACCR125" Or Key = "ACCR310" Then
            Label35.ForeColor = &HFF0000
         Else
            Label35.ForeColor = &H80000012
         End If
              
         If Key = "ACCR515" Then
           Label35.Caption = "สิ้นสุด ณ วันที่"
           Label33.Visible = False
           mskDate(INDEX_DATE_R508_TO).Visible = False
           cmdDate(INDEX_DATE_R508_TO).Visible = False
         Else
           Label35.Caption = "วันที่"
           Label33.Visible = True
           mskDate(INDEX_DATE_R508_TO).Visible = True
           cmdDate(INDEX_DATE_R508_TO).Visible = True
         End If

         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
    
         '====================================================================================
      Case "ACCR509"
            FrameCondition(3).Visible = True
            fraACCR522.Visible = False
         
            lblPeriod(2).ForeColor = &HFF0000
            Label38.Visible = True
            cboRenterType(0).Visible = True
            Label40.Visible = True
            txtRenterCode(0).Visible = True
            cmdRenter(0).Visible = True
            txtRenterName(0).Visible = True
            lblPeriod(2).Visible = True
            cboPeriod(6).Visible = True
         
            txtYear(INDEX_YEAR_R509).Text = gUser.Default_Budget_Year
            cboPeriod(INDEX_PERIOD_R509).listindex = -1
            cboPeriod(INDEX_PERIOD_R509_TO).listindex = -1
            cboRenterType(INDEX_RENTER_TYPE_R509).listindex = 4
            txtRenterCode(INDEX_RENTER_CODE_R509).Text = ""
            
            If txtYear(INDEX_YEAR_R509).Visible And txtYear(INDEX_YEAR_R509).Enabled Then
               txtYear(INDEX_YEAR_R509).SetFocus
            End If
            
            cmdExportFile.Visible = False
            cmdPrint.Visible = True
            cmdPreview.Visible = True
            cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
            cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
    
         '====================================================================================
      Case "ACCR510"
         FrameCondition(4).Visible = True
         
         txtYear(INDEX_YEAR_R510).Text = gUser.Default_Budget_Year
         cboPeriod(INDEX_PERIOD_R510).listindex = -1
         mskOrg(INDEX_ORG_R510).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R510).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R510).Text = gUser.ORG_NAME
         cboPassFrom.listindex = -1
         txtJournalNo.Text = ""
         
         If txtYear(INDEX_YEAR_R510).Visible And txtYear(INDEX_YEAR_R510).Enabled Then
            txtYear(INDEX_YEAR_R510).SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
                
         '====================================================================================
      Case "ACCR511"
         FrameCondition(5).Visible = True
         
         txtYear(INDEX_YEAR_R511).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R511).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R511).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R511).Text = gUser.ORG_NAME
         mskDate(INDEX_DATE_R511_FROM).Text = gConstMskDate
         mskDate(INDEX_DATE_R511_TO).Text = gConstMskDate
         cboRefDocType.listindex = 0
         
         If txtYear(INDEX_YEAR_R511).Visible And txtYear(INDEX_YEAR_R511).Enabled Then
            txtYear(INDEX_YEAR_R511).SetFocus
         End If
        
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR516", "ACCR517", "ACCR529"
         FrameCondition(6).Visible = True
         
         cboReportType.listindex = 2
         txtYear(INDEX_YEAR_R516).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R516).Text = gConstOrgFormat
         mskOrg(INDEX_ORG_R516).tag = ""
         txtOrgName(INDEX_ORG_R516).Text = ""
         cboPeriod(INDEX_PERIOD_R516).listindex = -1
         
         If txtYear(INDEX_YEAR_R516).Visible And txtYear(INDEX_YEAR_R516).Enabled Then
            txtYear(INDEX_YEAR_R516).SetFocus
         End If
    
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR518"
         FrameCondition(7).Visible = True
         
         mskOrg(INDEX_ORG_R518).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R518).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R518).Text = gUser.ORG_NAME
         txtYear(INDEX_YEAR_R518).Text = gUser.Default_Budget_Year
         
         If txtYear(INDEX_YEAR_R518).Visible And txtYear(INDEX_YEAR_R518).Enabled Then
            txtYear(INDEX_YEAR_R518).SetFocus
         End If
             
         chkCloseBgFlag(2).Visible = False
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
             
         '====================================================================================
      Case "ACCR519"
         lblPaperSize.Caption = "ขนาดกระดาษ Legal"
         FrameCondition(8).Visible = True
         
         txtYear(INDEX_YEAR_R519).Text = gUser.Default_Budget_Year
         
         If txtYear(INDEX_YEAR_R519).Visible And txtYear(INDEX_YEAR_R519).Enabled Then
            txtYear(INDEX_YEAR_R519).SetFocus
         End If
    
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR512"
         FrameCondition(9).Visible = True
         
         txtYear(INDEX_YEAR_R512).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R512).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R512).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R512).Text = gUser.ORG_NAME
         cboPeriod(INDEX_PERIOD_R512).listindex = -1
         cboPeriod(INDEX_PERIOD_R512_TO).listindex = -1
         txtAccCode(0).Text = ""
         txtAccCode(0).tag = ""
         txtAccName(0).Text = ""
         chkCloseBgFlag(1).value = 0
         
         If txtYear(INDEX_YEAR_R512).Visible And txtYear(INDEX_YEAR_R512).Enabled Then
            txtYear(INDEX_YEAR_R512).SetFocus
         End If
    
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR514", "ACCR526"
         FrameCondition(10).Visible = True
         
         txtYear(INDEX_YEAR_R514).Text = gUser.Default_Budget_Year
         mskOrg(INDEX_ORG_R514).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(INDEX_ORG_R514).tag = gUser.ORG_ID
         txtOrgName(INDEX_ORG_R514).Text = gUser.ORG_NAME
         txtSupplierCode.Text = ""
         txtSupplierCode.tag = ""
         txtSupplierName.Text = ""
         
         If txtYear(INDEX_YEAR_R514).Visible And txtYear(INDEX_YEAR_R514).Enabled Then
            txtYear(INDEX_YEAR_R514).SetFocus
         End If
    
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
         '====================================================================================
      Case "ACCR520"
         FrameCondition(11).Visible = True
         
         txtYear(INDEX_YEAR_R520).Text = gUser.Default_Budget_Year
         OptAfter.value = True
         
         If txtYear(INDEX_YEAR_R520).Visible And txtYear(INDEX_YEAR_R520).Enabled Then
            txtYear(INDEX_YEAR_R520).SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPreview.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
    '====================================================================================
      Case "ACCR522"
            FrameCondition(3).Visible = True
            fraACCR522.Visible = True
            fraACCR522.Top = 1080
            
            lblPeriod(2).ForeColor = &H0&
            Label38.Visible = False
            cboRenterType(0).Visible = False
            Label40.Visible = False
            txtRenterCode(0).Visible = False
            cmdRenter(0).Visible = False
            txtRenterName(0).Visible = False
            lblPeriod(2).Visible = False
            cboPeriod(6).Visible = False
                  
            txtYear(4).Text = gUser.Default_Budget_Year

            Call LoadComboBudgetMonth(cboPeriod(1), False, True)

            If txtYear(4).Visible And txtYear(4).Enabled Then
               txtYear(4).SetFocus
            End If

            cmdExportFile.Visible = False
            cmdPrint.Visible = True
            cmdPreview.Visible = True
            cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
            cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
        
        '==========================================================================================
    Case "ACCR131"
         FrameCondition(22).Visible = True
         
         txtYear(21).Text = gUser.Default_Budget_Year
         mskDate(15).Text = gConstMskDate
'         txtAccCode(1).Text = ""
'         txtAccCode(1).tag = ""
'         txtAccName(1).Text = ""
         mskOrg(23).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(23).tag = gUser.ORG_ID
         txtOrgName(23).Text = gUser.ORG_NAME
         mskOrg(24).Text = gConstOrgFormat
         mskOrg(24).tag = ""
         txtOrgName(24).Text = ""
         cboExpName.Text = ""
                 
         If txtYear(21).Visible And txtYear(21).Enabled Then
            txtYear(21).SetFocus
         End If
    
         cmdExportFile.Visible = True
         cmdExportFile.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPrint.Visible = False
         cmdPreview.Visible = False
         
    '==========================================================================================
    Case "ACCR537"
         FrameCondition(23).Visible = True
         txtYear222.Text = gUser.Default_Budget_Year
         mskDate(16).Text = gConstMskDate
         mskOrg(25).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(25).tag = gUser.ORG_ID
         txtOrgName(25).Text = gUser.ORG_NAME
         mskOrg(26).Text = gConstOrgFormat
         mskOrg(26).tag = ""
         txtOrgName(26).Text = ""
         cboDataGroup.listindex = 0
         
         If txtYear222.Visible And txtYear222.Enabled Then
            txtYear222.SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)

    '==========================================================================================
    Case "ACCR538"
         FrameCondition(24).Visible = True
         txtYear(22).Text = gUser.Default_Budget_Year
         txtAccCode(1).Text = ""
         txtAccCode(1).tag = ""
         txtAccName(1).Text = ""
         mskOrg(27).Text = Format_Org(gUser.ORG_FULLCODE)
         mskOrg(27).tag = gUser.ORG_ID
         txtOrgName(27).Text = gUser.ORG_NAME
         mskOrg(28).Text = gConstOrgFormat
         mskOrg(28).tag = ""
         txtOrgName(28).Text = ""
         mskDate(17).Text = gConstMskDate
         mskDate(18).Text = gConstMskDate
         
         If txtYear(22).Visible And txtYear(22).Enabled Then
            txtYear(22).SetFocus
         End If
         
         cmdExportFile.Visible = False
         cmdPrint.Visible = True
         cmdPrint.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         cmdPreview.Visible = True
         cmdPreview.Enabled = cBoolTag(treeReport.SelectedItem.tag)
         
   End Select
   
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

'==================================================
Private Sub Form_Load()
On Error GoTo ErrHandle
 Dim i As Integer
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me)
   Call LoadReport
   Call InitData
   
   Set mClsExpense = New clsExpense
   
   cmdPreview.Enabled = False
   cmdExportFile.Enabled = False
   cmdPrint.Enabled = False
   lblPaperSize.Caption = ""
   Call SetTreePermission("REPORT_M", treeReport)
     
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmACCS523 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFOR_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_Change(Index As Integer)
On Error GoTo ErrHandle
   
   txtAccCode(Index).tag = ""
   txtAccName(Index).Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAccCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sAccId As String
   Dim sAccCode As String
   Dim sAccName As String
   Dim indexYear As Integer

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Index = 0 Then
        indexYear = INDEX_YEAR_R512
   Else
        indexYear = 22
   End If
   
   If txtAccCode(Index).Text = "" Then
      MsgBox GetMsg(Missing_Data, "รหัสบัญชี"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtAccCode(Index).Visible And txtAccCode(Index).Enabled Then
         txtAccCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtYear(indexYear).Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      If txtYear(indexYear).Visible And txtYear(indexYear).Enabled Then
         txtYear(indexYear).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetAccountLookup(txtYear(indexYear).Text, txtAccCode(Index).Text, sAccId, sAccCode, sAccName, , "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   txtAccCode(Index).tag = sAccId
   txtAccName(Index).Text = sAccName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJournalNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtJournalNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJournalNo_GotFocus")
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
      Case INDEX_RENTER_CODE_R509
         If Not AccGetRenter(cboRenterType(INDEX_RENTER_TYPE_R509), txtRenterCode(INDEX_RENTER_CODE_R509), txtRenterName(INDEX_RENTER_CODE_R509), cls) Then
            GoTo BEFORE_EXIT
         End If
         
      Case INDEX_RENTER_CODE_R212
         If Not AccGetRenter(cboRenterType(INDEX_RENTER_TYPE_R212), txtRenterCode(INDEX_RENTER_TYPE_R212), txtRenterName(INDEX_RENTER_TYPE_R212), cls) Then
            GoTo BEFORE_EXIT
         End If
         
   End Select

BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReportCode_Change()
On Error GoTo ErrHandle
   
   txtReportCode.tag = ""
   txtReportName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReportCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtReportCode.Text, lblReportCode.Caption, 7, 7, True) Then
      mLock.UnlockUI
      If txtReportCode.Visible And txtReportCode.Enabled Then
         txtReportCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Dim sPrintFormat As String
   
   If Not LoadDataReport(txtReportCode, txtReportName, sPrintFormat) Then
      GoTo BEFORE_EXIT
   End If
   
   txtReportCode.tag = sPrintFormat

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReportCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_Change()
On Error GoTo ErrHandle

   txtSupplierCode.tag = ""
   txtSupplierName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSupplierCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSupplierCode.Text, "ผู้ขาย", 4, 4, True) Then
      mLock.UnlockUI
      If txtSupplierCode.Visible And txtSupplierCode.Enabled Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrg(INDEX_ORG_R514), txtOrgName(INDEX_ORG_R514), "หน่วยงาน", True) Then
      mLock.UnlockUI
      If mskOrg(INDEX_ORG_R514).Visible And mskOrg(INDEX_ORG_R514).Enabled Then
         mskOrg(INDEX_ORG_R514).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetSupplier Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case INDEX_YEAR_R503
         Call DefaultYear(txtYear(INDEX_YEAR_R503), cboMonth(INDEX_MONTH_R503), txtYear(INDEX_MONTHYEAR_R503))
      Case INDEX_YEAR_R512
         txtAccCode(0).Text = ""
         txtAccCode(0).tag = ""
         txtAccName(0).Text = ""
      Case INDEX_YEAR_R131
        cboExpName.Clear
        If Len(Trim$(txtYear(21).Text)) = 4 Then
            Set mClsExpense = New clsExpense
            Call mClsExpense.Init("", txtYear(21).Text, Exp_All)
            Call mClsExpense.LoadData_CboExpenseName(cboExpName, True)
        End If
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LstACCE520(ByRef mArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   
    Dim rcode As Long
    Dim pSASD As Long
    Dim RowCount As Long
    Dim i As Long
    Dim pdata(0 To ECOL.C_COUNT) As String
    Dim cls As clsPipeData
    Dim strTemp As String
    Dim dbl_before_dr As Double
    Dim dbl_before_cr As Double
    Dim dbl_october_dr As Double
    Dim dbl_october_cr As Double
    Dim dbl_november_dr As Double
    Dim dbl_november_cr As Double
    Dim dbl_december_dr As Double
    Dim dbl_december_cr As Double
    Dim dbl_january_dr As Double
    Dim dbl_january_cr As Double
    Dim dbl_febuary_dr As Double
    Dim dbl_febuary_cr As Double
    Dim dbl_march_dr As Double
    Dim dbl_march_cr As Double
    Dim dbl_april_dr As Double
    Dim dbl_april_cr As Double
    Dim dbl_may_dr As Double
    Dim dbl_may_cr As Double
    Dim dbl_june_dr As Double
    Dim dbl_june_cr As Double
    Dim dbl_july_dr As Double
    Dim dbl_july_cr As Double
    Dim dbl_august_dr As Double
    Dim dbl_august_cr As Double
    Dim dbl_september_dr As Double
    Dim dbl_september_cr As Double
    Dim dbl_after_dr As Double
    Dim dbl_after_cr As Double
    Dim dbl_close_dr As Double
    Dim dbl_close_cr As Double
    Dim dbl_after_last_dr As Double
    Dim dbl_after_last_cr As Double

    dbl_before_dr = 0
    dbl_before_cr = 0
    dbl_october_dr = 0
    dbl_october_cr = 0
    dbl_november_dr = 0
    dbl_november_cr = 0
    dbl_december_dr = 0
    dbl_december_cr = 0
    dbl_january_dr = 0
    dbl_january_cr = 0
    dbl_febuary_dr = 0
    dbl_febuary_cr = 0
    dbl_march_dr = 0
    dbl_march_cr = 0
    dbl_april_dr = 0
    dbl_april_cr = 0
    dbl_may_dr = 0
    dbl_may_cr = 0
    dbl_june_dr = 0
    dbl_june_cr = 0
    dbl_july_dr = 0
    dbl_july_cr = 0
    dbl_august_dr = 0
    dbl_august_cr = 0
    dbl_september_dr = 0
    dbl_september_cr = 0
    dbl_after_dr = 0
    dbl_after_cr = 0
    dbl_close_dr = 0
    dbl_close_cr = 0
    dbl_after_last_dr = 0
    dbl_after_last_cr = 0
    
   Dim sTmpNo As String

   LstACCE520 = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear(INDEX_YEAR_R518).Text) Then GoTo BEFORE_EXIT

   If mskOrg(INDEX_ORG_R518).tag <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrg(INDEX_ORG_R518).tag) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A5_RepACCR520", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set mArray = New CgrdArray
   Call mArray.Init(ECOL.C_COUNT)

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, ECOL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(ECOL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(ECOL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(ECOL.C_OCTOBER_DR_AMT, "OCTOBER_DR_AMT")
   Call cls.SetValue(ECOL.C_OCTOBER_CR_AMT, "OCTOBER_CR_AMT")
   Call cls.SetValue(ECOL.C_NOVEMBER_DR_AMT, "NOVEMBER_DR_AMT")
   Call cls.SetValue(ECOL.C_NOVEMBER_CR_AMT, "NOVEMBER_CR_AMT")
   Call cls.SetValue(ECOL.C_DECEMBER_DR_AMT, "DECEMBER_DR_AMT")
   Call cls.SetValue(ECOL.C_DECEMBER_CR_AMT, "DECEMBER_CR_AMT")
   Call cls.SetValue(ECOL.C_BEFORE_DR_AMT, "BEFORE_DR_AMT")
   Call cls.SetValue(ECOL.C_BEFORE_CR_AMT, "BEFORE_CR_AMT")
   Call cls.SetValue(ECOL.C_JANUARY_DR_AMT, "JANUARY_DR_AMT")
   Call cls.SetValue(ECOL.C_JANUARY_CR_AMT, "JANUARY_CR_AMT")
   Call cls.SetValue(ECOL.C_FEBUARY_DR_AMT, "FEBUARY_DR_AMT")
   Call cls.SetValue(ECOL.C_FEBUARY_CR_AMT, "FEBUARY_CR_AMT")
   Call cls.SetValue(ECOL.C_MARCH_DR_AMT, "MARCH_DR_AMT")
   Call cls.SetValue(ECOL.C_MARCH_CR_AMT, "MARCH_CR_AMT")
   Call cls.SetValue(ECOL.C_APRIL_DR_AMT, "APRIL_DR_AMT")
   Call cls.SetValue(ECOL.C_APRIL_CR_AMT, "APRIL_CR_AMT")
   Call cls.SetValue(ECOL.C_MAY_DR_AMT, "MAY_DR_AMT")
   Call cls.SetValue(ECOL.C_MAY_CR_AMT, "MAY_CR_AMT")
   Call cls.SetValue(ECOL.C_JUNE_DR_AMT, "JUNE_DR_AMT")
   Call cls.SetValue(ECOL.C_JUNE_CR_AMT, "JUNE_CR_AMT")
   Call cls.SetValue(ECOL.C_JULY_DR_AMT, "JULY_DR_AMT")
   Call cls.SetValue(ECOL.C_JULY_CR_AMT, "JULY_CR_AMT")
   Call cls.SetValue(ECOL.C_AUGUST_DR_AMT, "AUGUST_DR_AMT")
   Call cls.SetValue(ECOL.C_AUGUST_CR_AMT, "AUGUST_CR_AMT")
   Call cls.SetValue(ECOL.C_SEPTEMBER_DR_AMT, "SEPTEMBER_DR_AMT")
   Call cls.SetValue(ECOL.C_SEPTEMBER_CR_AMT, "SEPTEMBER_CR_AMT")
   Call cls.SetValue(ECOL.C_AFTER_DR_AMT, "AFTER_DR_AMT")
   Call cls.SetValue(ECOL.C_AFTER_CR_AMT, "AFTER_CR_AMT")
   Call cls.SetValue(ECOL.C_CLOSE_DR_AMT, "LSEP_DR_AMT")
   Call cls.SetValue(ECOL.C_CLOSE_CR_AMT, "LSEP_CR_AMT")
   Call cls.SetValue(ECOL.C_AFTER_LAST_DR, "AFTER_LAST_DR")
   Call cls.SetValue(ECOL.C_AFTER_LAST_CR, "AFTER_LAST_CR")

   For i = 1 To RowCount
      pdata(ECOL.C_ACC_CODE) = cls.GetValue(ECOL.C_ACC_CODE)
      pdata(ECOL.C_ACC_NAME) = cls.GetValue(ECOL.C_ACC_NAME)
      
      strTemp = cls.GetValue(ECOL.C_BEFORE_DR_AMT)
      dbl_before_dr = dbl_before_dr + CDbl(strTemp)
      pdata(ECOL.C_BEFORE_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_BEFORE_CR_AMT)
      dbl_before_cr = dbl_before_cr + CDbl(strTemp)
      pdata(ECOL.C_BEFORE_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_OCTOBER_DR_AMT)
      dbl_october_dr = dbl_october_dr + CDbl(strTemp)
      pdata(ECOL.C_OCTOBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_OCTOBER_CR_AMT)
      dbl_october_cr = dbl_october_cr + CDbl(strTemp)
      pdata(ECOL.C_OCTOBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_NOVEMBER_DR_AMT)
      dbl_november_dr = dbl_november_dr + CDbl(strTemp)
      pdata(ECOL.C_NOVEMBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_NOVEMBER_CR_AMT)
      dbl_november_cr = dbl_november_cr + CDbl(strTemp)
      pdata(ECOL.C_NOVEMBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_DECEMBER_DR_AMT)
      dbl_december_dr = dbl_december_dr + CDbl(strTemp)
      pdata(ECOL.C_DECEMBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_DECEMBER_CR_AMT)
      dbl_december_cr = dbl_december_cr + CDbl(strTemp)
      pdata(ECOL.C_DECEMBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JANUARY_DR_AMT)
      dbl_january_dr = dbl_january_dr + CDbl(strTemp)
      pdata(ECOL.C_JANUARY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JANUARY_CR_AMT)
      dbl_january_cr = dbl_january_cr + CDbl(strTemp)
      pdata(ECOL.C_JANUARY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_FEBUARY_DR_AMT)
      dbl_febuary_dr = dbl_febuary_dr + CDbl(strTemp)
      pdata(ECOL.C_FEBUARY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_FEBUARY_CR_AMT)
      dbl_febuary_cr = dbl_febuary_cr + CDbl(strTemp)
      pdata(ECOL.C_FEBUARY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MARCH_DR_AMT)
      dbl_march_dr = dbl_march_dr + CDbl(strTemp)
      pdata(ECOL.C_MARCH_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MARCH_CR_AMT)
      dbl_march_cr = dbl_march_cr + CDbl(strTemp)
      pdata(ECOL.C_MARCH_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_APRIL_DR_AMT)
      dbl_april_dr = dbl_april_dr + CDbl(strTemp)
      pdata(ECOL.C_APRIL_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_APRIL_CR_AMT)
      dbl_april_cr = dbl_april_cr + CDbl(strTemp)
      pdata(ECOL.C_APRIL_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MAY_DR_AMT)
      dbl_may_dr = dbl_may_dr + CDbl(strTemp)
      pdata(ECOL.C_MAY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_MAY_CR_AMT)
      dbl_may_cr = dbl_may_cr + CDbl(strTemp)
      pdata(ECOL.C_MAY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JUNE_DR_AMT)
      dbl_june_dr = dbl_june_dr + CDbl(strTemp)
      pdata(ECOL.C_JUNE_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JUNE_CR_AMT)
      dbl_june_cr = dbl_june_cr + CDbl(strTemp)
      pdata(ECOL.C_JUNE_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JULY_DR_AMT)
      dbl_july_dr = dbl_july_dr + CDbl(strTemp)
      pdata(ECOL.C_JULY_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_JULY_CR_AMT)
      dbl_july_cr = dbl_july_cr + CDbl(strTemp)
      pdata(ECOL.C_JULY_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AUGUST_DR_AMT)
      dbl_august_dr = dbl_august_dr + CDbl(strTemp)
      pdata(ECOL.C_AUGUST_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AUGUST_CR_AMT)
      dbl_august_cr = dbl_august_cr + CDbl(strTemp)
      pdata(ECOL.C_AUGUST_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_SEPTEMBER_DR_AMT)
      dbl_september_dr = dbl_september_dr + CDbl(strTemp)
      pdata(ECOL.C_SEPTEMBER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_SEPTEMBER_CR_AMT)
      dbl_september_cr = dbl_september_cr + CDbl(strTemp)
      pdata(ECOL.C_SEPTEMBER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_DR_AMT)
      dbl_after_dr = dbl_after_dr + CDbl(strTemp)
      pdata(ECOL.C_AFTER_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_CR_AMT)
      dbl_after_cr = dbl_after_cr + CDbl(strTemp)
      pdata(ECOL.C_AFTER_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_CLOSE_DR_AMT)
      dbl_close_dr = dbl_close_dr + CDbl(strTemp)
      pdata(ECOL.C_CLOSE_DR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_CLOSE_CR_AMT)
      dbl_close_cr = dbl_close_cr + CDbl(strTemp)
      pdata(ECOL.C_CLOSE_CR_AMT) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_LAST_DR)
      dbl_after_last_dr = dbl_after_last_dr + CDbl(strTemp)
      pdata(ECOL.C_AFTER_LAST_DR) = Format_Money(strTemp)
      
      strTemp = cls.GetValue(ECOL.C_AFTER_LAST_CR)
      dbl_after_last_cr = dbl_after_last_cr + CDbl(strTemp)
      pdata(ECOL.C_AFTER_LAST_CR) = Format_Money(strTemp)
      
      mArray.Add pdata
   Next i

    pdata(ECOL.C_ACC_CODE) = ""
    pdata(ECOL.C_ACC_NAME) = "รวมทั้งสิ้น"
    pdata(ECOL.C_BEFORE_DR_AMT) = Format_Money(str(dbl_before_dr))
    pdata(ECOL.C_BEFORE_CR_AMT) = Format_Money(str(dbl_before_cr))
    pdata(ECOL.C_OCTOBER_DR_AMT) = Format_Money(str(dbl_october_dr))
    pdata(ECOL.C_OCTOBER_CR_AMT) = Format_Money(str(dbl_october_cr))
    pdata(ECOL.C_NOVEMBER_DR_AMT) = Format_Money(str(dbl_november_dr))
    pdata(ECOL.C_NOVEMBER_CR_AMT) = Format_Money(str(dbl_november_cr))
    pdata(ECOL.C_DECEMBER_DR_AMT) = Format_Money(str(dbl_december_dr))
    pdata(ECOL.C_DECEMBER_CR_AMT) = Format_Money(str(dbl_december_cr))
    pdata(ECOL.C_JANUARY_DR_AMT) = Format_Money(str(dbl_january_dr))
    pdata(ECOL.C_JANUARY_CR_AMT) = Format_Money(str(dbl_january_cr))
    pdata(ECOL.C_FEBUARY_DR_AMT) = Format_Money(str(dbl_febuary_dr))
    pdata(ECOL.C_FEBUARY_CR_AMT) = Format_Money(str(dbl_febuary_cr))
    pdata(ECOL.C_MARCH_DR_AMT) = Format_Money(str(dbl_march_dr))
    pdata(ECOL.C_MARCH_CR_AMT) = Format_Money(str(dbl_march_cr))
    pdata(ECOL.C_APRIL_DR_AMT) = Format_Money(str(dbl_april_dr))
    pdata(ECOL.C_APRIL_CR_AMT) = Format_Money(str(dbl_april_cr))
    pdata(ECOL.C_MAY_DR_AMT) = Format_Money(str(dbl_may_dr))
    pdata(ECOL.C_MAY_CR_AMT) = Format_Money(str(dbl_may_cr))
    pdata(ECOL.C_JUNE_DR_AMT) = Format_Money(str(dbl_june_dr))
    pdata(ECOL.C_JUNE_CR_AMT) = Format_Money(str(dbl_june_cr))
    pdata(ECOL.C_JULY_DR_AMT) = Format_Money(str(dbl_july_dr))
    pdata(ECOL.C_JULY_CR_AMT) = Format_Money(str(dbl_july_cr))
    pdata(ECOL.C_AUGUST_DR_AMT) = Format_Money(str(dbl_august_dr))
    pdata(ECOL.C_AUGUST_CR_AMT) = Format_Money(str(dbl_august_cr))
    pdata(ECOL.C_SEPTEMBER_DR_AMT) = Format_Money(str(dbl_september_dr))
    pdata(ECOL.C_SEPTEMBER_CR_AMT) = Format_Money(str(dbl_september_cr))
    pdata(ECOL.C_AFTER_DR_AMT) = Format_Money(str(dbl_after_dr))
    pdata(ECOL.C_AFTER_CR_AMT) = Format_Money(str(dbl_after_cr))
    pdata(ECOL.C_CLOSE_DR_AMT) = Format_Money(str(dbl_close_dr))
    pdata(ECOL.C_CLOSE_CR_AMT) = Format_Money(str(dbl_close_cr))
    pdata(ECOL.C_AFTER_LAST_DR) = Format_Money(str(dbl_after_last_dr))
    pdata(ECOL.C_AFTER_LAST_CR) = Format_Money(str(dbl_after_last_cr))
    mArray.Add pdata
    
   LstACCE520 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstACCE520")
   Err.Raise gErrhandler.LastErrNo, "LstACCE520", gErrhandler.LastErrMsg
End Function
