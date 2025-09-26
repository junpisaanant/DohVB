VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS505 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7200
   ClientLeft      =   270
   ClientTop       =   945
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   9
      Top             =   6660
      Width           =   11445
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   12
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   105
         TabIndex        =   11
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   1575
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   11670
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   350
         Left            =   90
         TabIndex        =   13
         Top             =   6220
         Width           =   11310
         Begin EMS.SmartTextBox SmartTextBox6 
            Height          =   315
            Left            =   9765
            TabIndex        =   14
            Top             =   45
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox SmartTextBox5 
            Height          =   315
            Left            =   6795
            TabIndex        =   15
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox SmartTextBox4 
            Height          =   315
            Left            =   4005
            TabIndex        =   16
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox SmartTextBox7 
            Height          =   315
            Left            =   1170
            TabIndex        =   17
            Top             =   45
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   330
            Left            =   90
            TabIndex        =   18
            Top             =   90
            Width           =   11310
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่บันทึก : "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   2790
               TabIndex        =   22
               Top             =   45
               Width           =   1140
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้บับทึก : "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   0
               TabIndex        =   21
               Top             =   45
               Width           =   1050
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้แก้ไข : "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   5625
               TabIndex        =   20
               Top             =   45
               Width           =   1050
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่แก้ไข : "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   8280
               TabIndex        =   19
               Top             =   45
               Width           =   1365
            End
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5640
         Left            =   45
         TabIndex        =   2
         Top             =   585
         Width           =   11520
         Begin VB.Frame Frame10 
            BackColor       =   &H00FFFFFF&
            Height          =   1095
            Left            =   180
            TabIndex        =   33
            Top             =   3480
            Width           =   11235
            Begin VB.TextBox Text1 
               BackColor       =   &H00E0E0E0&
               Enabled         =   0   'False
               Height          =   315
               Left            =   1680
               TabIndex        =   59
               Top             =   240
               Width           =   915
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   375
               Index           =   1
               Left            =   2790
               Picture         =   "frmEMSS505.frx":0000
               Style           =   1  'Graphical
               TabIndex        =   46
               Top             =   570
               Width           =   375
            End
            Begin VB.Frame Frame9 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รายละเอียดการอนุมัติ"
               Height          =   900
               Left            =   3300
               TabIndex        =   34
               Top             =   120
               Width           =   7815
               Begin VB.OptionButton Option3 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "ให้หน่วยงานอื่นซ่อม"
                  Enabled         =   0   'False
                  Height          =   255
                  Left            =   1695
                  TabIndex        =   37
                  Top             =   240
                  Width           =   1770
               End
               Begin VB.OptionButton Option4 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "ต้นสังกัด"
                  Enabled         =   0   'False
                  Height          =   255
                  Left            =   240
                  TabIndex        =   36
                  Top             =   240
                  Value           =   -1  'True
                  Width           =   1035
               End
               Begin VB.CommandButton cmdFind 
                  Caption         =   "..."
                  Height          =   330
                  Index           =   0
                  Left            =   4215
                  TabIndex        =   35
                  Top             =   120
                  Width           =   375
               End
               Begin EMS.SmartTextBox SmartTextBox13 
                  Height          =   315
                  Left            =   3495
                  TabIndex        =   38
                  Top             =   135
                  Width           =   690
                  _ExtentX        =   1217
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
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox SmartTextBox14 
                  Height          =   315
                  Left            =   4635
                  TabIndex        =   39
                  Top             =   120
                  Width           =   2895
                  _ExtentX        =   5106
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
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox SmartTextBox2 
                  Height          =   315
                  Left            =   1800
                  TabIndex        =   40
                  Top             =   510
                  Width           =   1545
                  _ExtentX        =   2725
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
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox SmartTextBox3 
                  Height          =   315
                  Left            =   5640
                  TabIndex        =   41
                  Top             =   480
                  Width           =   1545
                  _ExtentX        =   2725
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
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
                  BackStyle       =   0  'Transparent
                  Caption         =   "งบประมาณค่าจ้างซ่อม"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   195
                  TabIndex        =   45
                  Top             =   540
                  Width           =   1530
               End
               Begin VB.Label Label19 
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   3420
                  TabIndex        =   44
                  Top             =   540
                  Width           =   375
               End
               Begin VB.Label Label18 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "งบประมาณค่าอะไหล่"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   4110
                  TabIndex        =   43
                  Top             =   540
                  Width           =   1455
               End
               Begin VB.Label Label17 
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  ForeColor       =   &H00000000&
                  Height          =   330
                  Left            =   7260
                  TabIndex        =   42
                  Top             =   540
                  Width           =   315
               End
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   285
               Index           =   1
               Left            =   1710
               TabIndex        =   47
               Top             =   615
               Width           =   1050
               _ExtentX        =   1852
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label lblPersonalID 
               Alignment       =   2  'Center
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "สถานะ"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   1080
               TabIndex        =   60
               Top             =   300
               Width           =   585
            End
            Begin VB.Label Label21 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่อนุมัติ/ไม่อนุมัติ"
               ForeColor       =   &H00FF0000&
               Height          =   210
               Left            =   180
               TabIndex        =   48
               Top             =   660
               Width           =   1500
            End
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00EECCAA&
            BorderStyle     =   0  'None
            Caption         =   "ข้อมูลเงินเดือน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2955
            Left            =   10080
            TabIndex        =   6
            Top             =   45
            Width           =   1380
            Begin VB.CommandButton Command1 
               Caption         =   "ระบบที่ซ่อม"
               Height          =   330
               Left            =   0
               TabIndex        =   7
               Top             =   2640
               Width           =   1380
            End
            Begin GridEX20.GridEX GridEX2 
               Height          =   2550
               Left            =   0
               TabIndex        =   8
               Top             =   45
               Width           =   1380
               _ExtentX        =   2434
               _ExtentY        =   4498
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               HeaderStyle     =   3
               MethodHoldFields=   -1  'True
               AllowColumnDrag =   0   'False
               AllowEdit       =   0   'False
               BorderStyle     =   3
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmEMSS505.frx":0700
               FormatStyle(2)  =   "frmEMSS505.frx":085C
               FormatStyle(3)  =   "frmEMSS505.frx":090C
               FormatStyle(4)  =   "frmEMSS505.frx":09C0
               FormatStyle(5)  =   "frmEMSS505.frx":0A98
               FormatStyle(6)  =   "frmEMSS505.frx":0B50
               ImageCount      =   0
               PrinterProperties=   "frmEMSS505.frx":0C30
            End
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   2550
            Left            =   75
            TabIndex        =   3
            Top             =   90
            Width           =   9975
            _ExtentX        =   17595
            _ExtentY        =   4498
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS505.frx":0E08
            FormatStyle(2)  =   "frmEMSS505.frx":0F64
            FormatStyle(3)  =   "frmEMSS505.frx":1014
            FormatStyle(4)  =   "frmEMSS505.frx":10C8
            FormatStyle(5)  =   "frmEMSS505.frx":11A0
            FormatStyle(6)  =   "frmEMSS505.frx":1258
            ImageCount      =   0
            PrinterProperties=   "frmEMSS505.frx":1338
         End
         Begin VB.Frame fraUIF2 
            BackColor       =   &H00FFFFFF&
            Height          =   915
            Left            =   60
            TabIndex        =   50
            Top             =   4680
            Width           =   11415
            Begin VB.CommandButton Command2 
               Caption         =   "บันทึก"
               Height          =   375
               Left            =   9960
               TabIndex        =   57
               Top             =   420
               Width           =   1335
            End
            Begin VB.CommandButton cmdCalen 
               Height          =   300
               Index           =   0
               Left            =   2040
               Picture         =   "frmEMSS505.frx":1510
               Style           =   1  'Graphical
               TabIndex        =   53
               Top             =   480
               Width           =   300
            End
            Begin VB.CheckBox Check1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ยกเลิกอนุมัติ"
               Height          =   195
               Left            =   120
               TabIndex        =   51
               Top             =   180
               Width           =   1275
            End
            Begin EMS.SmartTextBox SmartTextBox9 
               Height          =   615
               Left            =   3840
               TabIndex        =   52
               Top             =   180
               Width           =   6045
               _ExtentX        =   11509
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   0
               MultiLine       =   -1  'True
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
               Height          =   285
               Index           =   0
               Left            =   960
               TabIndex        =   54
               Top             =   480
               Width           =   1050
               _ExtentX        =   1852
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เหตุผลการยกเลิก"
               ForeColor       =   &H00000000&
               Height          =   210
               Left            =   2400
               TabIndex        =   58
               Top             =   180
               Width           =   1380
            End
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ยกเลิก"
               ForeColor       =   &H00FF0000&
               Height          =   210
               Left            =   0
               TabIndex        =   55
               Top             =   480
               Width           =   900
            End
         End
         Begin EMS.SmartTextBox SmartTextBox15 
            Height          =   315
            Left            =   8925
            TabIndex        =   56
            Top             =   2700
            Width           =   1110
            _ExtentX        =   1958
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   13758960
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   0
            MaxLength       =   4
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00FFFFFF&
            Height          =   1695
            Left            =   120
            TabIndex        =   4
            Top             =   2940
            Width           =   11370
            Begin MSMask.MaskEdBox MaskEdBox1 
               Height          =   330
               Left            =   1050
               TabIndex        =   23
               Top             =   165
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   582
               _Version        =   393216
               BackColor       =   14737632
               MaxLength       =   12
               Mask            =   "##-####-##-#"
               PromptChar      =   "_"
            End
            Begin EMS.SmartTextBox SmartTextBox10 
               Height          =   315
               Left            =   6750
               TabIndex        =   24
               Top             =   180
               Width           =   1410
               _ExtentX        =   2487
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
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox SmartTextBox11 
               Height          =   315
               Left            =   9285
               TabIndex        =   27
               Top             =   180
               Width           =   1590
               _ExtentX        =   2805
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
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin EMS.SmartTextBox SmartTextBox8 
               Height          =   315
               Left            =   2340
               TabIndex        =   49
               Top             =   180
               Width           =   2895
               _ExtentX        =   5106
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
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.Label Label13 
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   225
               Left            =   10935
               TabIndex        =   29
               Top             =   240
               Width           =   375
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ค่าอะไหล่"
               ForeColor       =   &H00000000&
               Height          =   225
               Left            =   8490
               TabIndex        =   28
               Top             =   240
               Width           =   735
            End
            Begin VB.Label Label7 
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   225
               Left            =   8175
               TabIndex        =   26
               Top             =   240
               Width           =   375
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประมาณค่าจ้างซ่อม"
               ForeColor       =   &H00000000&
               Height          =   225
               Left            =   5265
               TabIndex        =   25
               Top             =   240
               Width           =   1410
            End
            Begin VB.Label lblPersonalName 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "เครื่องจักรกล"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   60
               TabIndex        =   5
               Top             =   180
               Width           =   885
            End
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รวมงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   7110
            TabIndex        =   30
            Top             =   2745
            Width           =   1770
         End
         Begin VB.Shape Shape1 
            Height          =   5640
            Left            =   0
            Top             =   0
            Width           =   11520
         End
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame5"
         Height          =   420
         Left            =   45
         TabIndex        =   1
         Top             =   135
         Width           =   11535
         Begin VB.Label lblDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ  2546"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   14.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   375
            Left            =   135
            TabIndex        =   32
            Top             =   45
            Width           =   3855
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "330 : สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   14.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   5895
            TabIndex        =   31
            Top             =   45
            Width           =   5355
         End
      End
   End
End
Attribute VB_Name = "frmEMSS505"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS505"
Private mLock As New clsLockUI
'Private Const FORM_TITLE = "อนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ"
Private Const FORM_TITLE2 = "ยกเลิกอนุมัติเครื่องจักรกลซ่อมปรับปรุงสภาพ"

Dim mavarData() As Variant
Dim mRowCount As Long

Dim mavarData2() As Variant
Dim mRowCount2 As Long

Dim bMode As Boolean

Public Property Let setMode(bVal As Boolean)
   bMode = bVal
End Property

Private Sub cmdCalen_Click(index As Integer)
Call ClickCalendar(mskDate(index))
End Sub

Private Sub cmdFind_Click(index As Integer)
   frmEMSS_306.show 1
End Sub

Private Sub cmdSearch_Click()
  frmEMSS501s.show 1
End Sub

Private Sub Command1_Click()
   frmEMSS501_1.show 1
End Sub

Private Sub Form_Activate()
   frmMain.cStatusBar1.FormNo = MODULE_NAME
   'If bMode Then
   '   frmMain.lblScreenName.Caption = FORM_TITLE
  ' Else
      frmMain.lblScreenName.Caption = FORM_TITLE2
   'End If
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
'         cmdAdd.Enabled = True
'         cmdEdit.Enabled = True
'         cmdAdd.Visible = True
'         cmdEdit.Visible = True
'         cmdDelete.Visible = True
         cmdSearch.Visible = True
         cmdPrint.Visible = True
'         cmdSave.Visible = False
'         cmdCancel.Visible = False
         cmdExit.Visible = True
         
         'cmdSearch.Visible = False
         'cmdPrint.Visible = False
      Case Enum_ScrMode.Add
'         cmdAdd.Enabled = False
'         cmdEdit.Visible = False
'         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
'         cmdSave.Visible = True
'         cmdCancel.Visible = True
         cmdExit.Visible = False
      Case Enum_ScrMode.Edit
'         cmdAdd.Visible = False
'         cmdEdit.Enabled = False
'         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
'         cmdSave.Visible = True
'         cmdCancel.Visible = True
         cmdExit.Visible = False
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function


Private Sub InitGrid1()
Dim i As Integer
Dim j As Integer
Dim colNew As JSColumn

   Set colNew = GridEX1.Columns.Add("สถานะ", jgexText, , "") 'สถานะ
   colNew.Width = 1000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter

   Set colNew = GridEX1.Columns.Add("ความสำคัญ", jgexText, , "") 'ความสำคัญ
   colNew.Width = 1000
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("หมายเลขเครื่องจักรกล", jgexText, , "") 'หมายเลขเครื่องจักร
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("ยี่ห้อ", jgexText, , "") 'ยี่ห้อ
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("สังกัด", jgexText, , "") 'สังกัด
   colNew.Width = 600
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("มิเตอร์", jgexText, , "") 'มิเตอร์
   colNew.Width = 600
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("เกินอายุ", jgexText, , "") 'เกินอายุ
   colNew.Width = 650
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter

   Set colNew = GridEX1.Columns.Add("10", jgexText, , "")  '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("11", jgexText, , "") '11
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("12", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("1", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("2", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("3", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("4", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("5", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("6", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("7", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("8", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("9", jgexText, , "") '10
   colNew.Width = 230
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter

   Set colNew = GridEX1.Columns.Add("เวลาทำการ", jgexText, , "") 'เวลาทำการ
   colNew.Width = 900
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("ค่าจ้างซ่อม", jgexText, , "") 'ค่าจ้างซ่อม
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("ค่าอะไหล่", jgexText, , "") 'ค่าอะไหล่
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("วันที่อนุมัติ", jgexText, , "") 'วันที่อนุมัติ
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX1.Columns.Add("หน่วยงานที่ซ่อม", jgexText, , "") 'หน่วยงานที่ซ่อม
   colNew.Width = 1500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
    mRowCount = 2
    
    ReDim mavarData(1 To 24, 1 To mRowCount)
    For i = 8 To 19
         For j = 1 To 2
            mavarData(i, j) = "X"
         Next j
    Next i
         
    
'    'Filling the dataset
'   mavarData(1, 1) = "1": mavarData(2, 1) = "04 - 2392 97 - 2": mavarData(3, 1) = "เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 1) = "10000.00":  mavarData(5, 1) = ""
'   mavarData(1, 2) = "2": mavarData(2, 2) = "04 - 2392 97 - 3": mavarData(3, 2) = "เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 2) = "20000.00":       mavarData(5, 2) = ""
'   mavarData(1, 3) = "3": mavarData(2, 3) = "04 - 2400 97 - 8": mavarData(3, 3) = "เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 3) = "12,000.00": mavarData(5, 3) = ""
'   mavarData(1, 4) = "4": mavarData(2, 4) = "04 - 2401 97 - 9": mavarData(3, 4) = "เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 4) = "12,000.00": mavarData(5, 4) = ""
'   mavarData(1, 5) = "5": mavarData(2, 5) = "04 - 2402 97 - 0": mavarData(3, 5) = "เครื่องตัดหญ้าแบบสะพาย": mavarData(4, 5) = "15,000.00": mavarData(5, 5) = ""
'   mavarData(1, 6) = "6": mavarData(2, 6) = "44 - 6087 87 - 0": mavarData(3, 6) = "รถปิค-อัพ": mavarData(4, 6) = "500,000.00": mavarData(5, 6) = ""
'   mavarData(1, 7) = "7": mavarData(2, 6) = "44 - 6364 87 - 4": mavarData(3, 7) = "รถปิค-อัพ": mavarData(4, 6) = "550,000.00": mavarData(5, 6) = ""
   
End Sub

Private Sub InitGrid2()
Dim colNew As JSColumn

   Set colNew = GridEX2.Columns.Add("ระบบ", jgexText, , "") 'ระบบ
   colNew.Width = 600
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   Set colNew = GridEX2.Columns.Add("ซ่อม", jgexText, , "") '
   colNew.Width = 500
   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
   
   mRowCount2 = 12
   
    ReDim mavarData2(1 To 2, 1 To mRowCount2)
    
    mavarData2(1, 1) = "000": mavarData2(2, 1) = "X"
    mavarData2(1, 2) = "010": mavarData2(2, 2) = "X"
    mavarData2(1, 3) = "020": mavarData2(2, 3) = ""
   mavarData2(1, 4) = "030": mavarData2(2, 4) = ""
    mavarData2(1, 5) = "040": mavarData2(2, 5) = ""
     mavarData2(1, 6) = "050": mavarData2(2, 6) = ""
     mavarData2(1, 7) = "060": mavarData2(2, 7) = ""
     mavarData2(1, 8) = "070": mavarData2(2, 8) = ""
     mavarData2(1, 9) = "080": mavarData2(2, 9) = ""
     mavarData2(1, 10) = "090": mavarData2(2, 10) = ""
     mavarData2(1, 11) = "110": mavarData2(2, 11) = ""
     mavarData2(1, 12) = "130": mavarData2(2, 12) = ""
   
   
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If MsgBox("ต้องการสร้างแผนซ่อมปรับปรุงสภาพปี 2546 ใช่หรือไม่", vbOKCancel, "ยืนยันการสร้างแผน") = vbOK Then
      Call bSetUI(Add)
   End If
   Call bSetUI(Add)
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

   Call bSetUI(Initial)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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

   Call bSetUI(Edit)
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

Private Sub cmdExit_Click()
   Me.Hide
   Unload Me
End Sub



Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call bSetUI(Initial)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call bSetUI(Initial)
   Call InitGrid1
   Call InitGrid2
    
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridEX1_UnboundReadData _
(ByVal RowIndex As Long, ByVal Bookmark As Variant, _
ByVal Values As JSRowData)
Dim i As Integer
    'don't worry if the grid is sorted or if the
    'column positions are changed by the user
     For i = 1 To Values.Colcount
        Values(i) = mavarData(i, RowIndex)
    Next
End Sub

Private Sub GridEX2_UnboundReadData _
(ByVal RowIndex As Long, ByVal Bookmark As Variant, _
ByVal Values As JSRowData)
Dim i As Integer
    'don't worry if the grid is sorted or if the
    'column positions are changed by the user
     For i = 1 To Values.Colcount
        Values(i) = mavarData2(i, RowIndex)
    Next
End Sub


Private Sub GridEX1_UnboundUpdate(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
Dim i As Integer

On Error GoTo EH_UnboundUpdate

    'Decrease 1 to row index because the array is zero based
    'RowIndex = RowIndex - 1
    For i = 1 To Values.Colcount
        mavarData(i, RowIndex) = Values(i)
    Next
    Exit Sub
    
EH_UnboundUpdate:
    MsgBox err.Description, vbExclamation, "Unbound Sample"
End Sub

Private Sub GridEX2_UnboundUpdate(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
Dim i As Integer

On Error GoTo EH_UnboundUpdate

    'Decrease 1 to row index because the array is zero based
    'RowIndex = RowIndex - 1
    For i = 1 To Values.Colcount
        mavarData2(i, RowIndex) = Values(i)
    Next
    Exit Sub
    
EH_UnboundUpdate:
    MsgBox err.Description, vbExclamation, "Unbound Sample"
End Sub

Private Sub GridEX1_ColumnHeaderClick(ByVal Column As JSColumn)

Dim intSortOrder As Integer
Dim jgrTemp As JSGroup

    If Column.IsGrouped Then
        'Get the JSGroup object for this column
        
        For Each jgrTemp In GridEX1.Groups
            If jgrTemp.ColIndex = Column.index Then
                'Make the same as when the group is clicked and exit
                
                GridEX1_GroupByBoxHeaderClick jgrTemp
                Exit Sub
            End If
        Next
    Else
        'get the sort order of the clicked column
        
        intSortOrder = Column.SortOrder
        'remove all sortkeys
        
        GridEX1.SortKeys.Clear
        If intSortOrder = jgexSortAscending Then
            'if the clicked column is sorted in ascending order then
            'sort it in descending order
            
            GridEX1.SortKeys.Add Column.index, jgexSortDescending
        Else
            'if the clicked column  is not sorted
            'or sorted in descending order then
            'sort it in ascending order
            
            GridEX1.SortKeys.Add Column.index, jgexSortAscending
        End If
    End If
    
End Sub

Private Sub GridEX1_GroupByBoxHeaderClick(ByVal Group As JSGroup)

    'This changes the group's sort order
    
    Group.SortOrder = -Group.SortOrder
    
    'The previous line has the same effect as the following lines:
    
'    If Group.SortOrder = jgexSortAscending Then
'        Group.SortOrder = jgexSortDescending
'    Else
'        Group.SortOrder = jgexSortAscending
'    End If

End Sub

Private Sub GridEX2_GroupByBoxHeaderClick(ByVal Group As JSGroup)

    'This changes the group's sort order
    
    Group.SortOrder = -Group.SortOrder
    
    'The previous line has the same effect as the following lines:
    
'    If Group.SortOrder = jgexSortAscending Then
'        Group.SortOrder = jgexSortDescending
'    Else
'        Group.SortOrder = jgexSortAscending
'    End If

End Sub




