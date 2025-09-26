VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS451 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   1065
   ClientTop       =   1215
   ClientWidth     =   12120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   12120
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   360
      Left            =   90
      TabIndex        =   45
      Top             =   6660
      Width           =   11355
      Begin VB.CommandButton CmdProcess 
         Caption         =   "ปรับปรุงดัชนีสภาพทะเบียน"
         Height          =   375
         Left            =   7140
         TabIndex        =   22
         Top             =   -30
         Width           =   2055
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5730
         TabIndex        =   21
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4290
         TabIndex        =   20
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   9990
         TabIndex        =   24
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8580
         TabIndex        =   23
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2850
         TabIndex        =   19
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1410
         TabIndex        =   18
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   17
         Top             =   -15
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   9990
         TabIndex        =   25
         Top             =   -15
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   60
      TabIndex        =   29
      Top             =   -150
      Width           =   11550
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   57
         Top             =   6390
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrDate 
            Height          =   315
            Left            =   3960
            TabIndex        =   58
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546   23:59:59"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtUsrUpdateDate 
            Height          =   315
            Left            =   9675
            TabIndex        =   59
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "31/12/2546  23:59:59"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtUsrCreate 
            Height          =   315
            Left            =   1080
            TabIndex        =   60
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtUsrUpdate 
            Height          =   315
            Left            =   6705
            TabIndex        =   61
            Top             =   0
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "USER LOGIN"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8280
            TabIndex        =   65
            Top             =   45
            Width           =   1365
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5625
            TabIndex        =   64
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   0
            TabIndex        =   63
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2790
            TabIndex        =   62
            Top             =   45
            Width           =   1140
         End
      End
      Begin VB.Frame fraBackGround 
         BackColor       =   &H00FFFFFF&
         Height          =   4785
         Left            =   90
         TabIndex        =   43
         Top             =   1590
         Width           =   11355
         Begin EMS_Control.SmartTab stbDetail 
            Height          =   330
            Left            =   45
            TabIndex        =   7
            Top             =   60
            Width           =   2670
            _ExtentX        =   4710
            _ExtentY        =   582
            CaptionColor    =   4210752
            BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            DisableCaptionColor=   14737632
            FocusLineColor  =   0
            MenuStyle       =   0
            FixWidth        =   0   'False
         End
         Begin VB.Frame fra3 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ข้อเสนอแนะ"
            Height          =   4245
            Left            =   120
            TabIndex        =   47
            Top             =   480
            Width           =   11220
            Begin VB.Frame fra3_1 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ข้อมูลเสนอแนะ"
               Height          =   3045
               Left            =   285
               TabIndex        =   48
               Top             =   555
               Width           =   10635
               Begin VB.CommandButton cmdDateCheck 
                  Height          =   315
                  Left            =   5370
                  Picture         =   "frmEMSS451.frx":0000
                  Style           =   1  'Graphical
                  TabIndex        =   78
                  TabStop         =   0   'False
                  Top             =   1860
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRemark 
                  Height          =   1245
                  Left            =   3900
                  TabIndex        =   15
                  Top             =   540
                  Width           =   3465
                  _ExtentX        =   6112
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  MaxValue        =   0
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
               Begin MSMask.MaskEdBox mskDateCheck 
                  Height          =   285
                  Left            =   3900
                  TabIndex        =   16
                  Top             =   1860
                  Width           =   1410
                  _ExtentX        =   2487
                  _ExtentY        =   503
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.ComboSelect cboEvaluateName 
                  Height          =   315
                  Left            =   3900
                  TabIndex        =   82
                  Top             =   2190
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
               Begin VB.Label Label68 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ตรวจสภาพวันที่"
                  ForeColor       =   &H00FF0000&
                  Height          =   285
                  Left            =   1005
                  TabIndex        =   74
                  Top             =   1905
                  Width           =   2850
               End
               Begin VB.Label Label66 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ข้อเสนอแนะ"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   990
                  TabIndex        =   72
                  Top             =   495
                  Width           =   2850
               End
               Begin VB.Label Label48 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ลงชื่อผู้ตรวจสภาพ"
                  ForeColor       =   &H00FF0000&
                  Height          =   285
                  Left            =   2520
                  TabIndex        =   69
                  Top             =   2250
                  Width           =   1320
               End
            End
         End
         Begin VB.Frame fra1 
            BackColor       =   &H00E8EFE0&
            Caption         =   "ข้อมูลการตรวจสภาพเครื่องจักรกล ทั่วไป"
            Height          =   4290
            Left            =   390
            TabIndex        =   44
            Top             =   480
            Width           =   10890
            Begin VB.ComboBox CboSelect 
               Height          =   315
               Index           =   1
               ItemData        =   "frmEMSS451.frx":0700
               Left            =   9210
               List            =   "frmEMSS451.frx":070D
               Style           =   2  'Dropdown List
               TabIndex        =   12
               Top             =   2055
               Width           =   1575
            End
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Index           =   3
               Left            =   10785
               TabIndex        =   76
               TabStop         =   0   'False
               Top             =   3555
               Width           =   375
            End
            Begin VB.ComboBox CboSelect 
               Height          =   315
               Index           =   0
               ItemData        =   "frmEMSS451.frx":0721
               Left            =   9210
               List            =   "frmEMSS451.frx":072B
               Style           =   2  'Dropdown List
               TabIndex        =   10
               Top             =   525
               Width           =   1575
            End
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   2
               Left            =   10785
               Picture         =   "frmEMSS451.frx":073C
               Style           =   1  'Graphical
               TabIndex        =   52
               TabStop         =   0   'False
               Top             =   2820
               Width           =   390
            End
            Begin VB.CommandButton cmdDate 
               Height          =   315
               Index           =   1
               Left            =   10785
               Picture         =   "frmEMSS451.frx":0E3C
               Style           =   1  'Graphical
               TabIndex        =   50
               TabStop         =   0   'False
               Top             =   1275
               Width           =   390
            End
            Begin VB.CommandButton cmdState 
               Caption         =   "คำนวณดัชนีสภาพ"
               Height          =   375
               Left            =   75
               TabIndex        =   27
               TabStop         =   0   'False
               Top             =   3915
               Width           =   1395
            End
            Begin GridEX20.GridEX grdSystem 
               Height          =   3750
               Left            =   75
               TabIndex        =   8
               Top             =   135
               Width           =   4275
               _ExtentX        =   7541
               _ExtentY        =   6615
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               HeaderStyle     =   3
               MethodHoldFields=   -1  'True
               BorderStyle     =   3
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmEMSS451.frx":153C
               FormatStyle(2)  =   "frmEMSS451.frx":1698
               FormatStyle(3)  =   "frmEMSS451.frx":1748
               FormatStyle(4)  =   "frmEMSS451.frx":17FC
               FormatStyle(5)  =   "frmEMSS451.frx":18D4
               FormatStyle(6)  =   "frmEMSS451.frx":198C
               ImageCount      =   0
               PrinterProperties=   "frmEMSS451.frx":1A6C
            End
            Begin GridEX20.GridEX grdSummary 
               Height          =   3750
               Left            =   4425
               TabIndex        =   9
               Top             =   135
               Width           =   4695
               _ExtentX        =   8281
               _ExtentY        =   6615
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               HeaderStyle     =   3
               MethodHoldFields=   -1  'True
               BorderStyle     =   3
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmEMSS451.frx":1C44
               FormatStyle(2)  =   "frmEMSS451.frx":1DA0
               FormatStyle(3)  =   "frmEMSS451.frx":1E50
               FormatStyle(4)  =   "frmEMSS451.frx":1F04
               FormatStyle(5)  =   "frmEMSS451.frx":1FDC
               FormatStyle(6)  =   "frmEMSS451.frx":2094
               ImageCount      =   0
               PrinterProperties=   "frmEMSS451.frx":2174
            End
            Begin EMS.SmartTextBox txtIndex 
               Height          =   315
               Index           =   0
               Left            =   6960
               TabIndex        =   67
               Top             =   3915
               Width           =   600
               _ExtentX        =   1058
               _ExtentY        =   556
               Alignment       =   2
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
            Begin EMS.SmartTextBox txtIndex 
               Height          =   315
               Index           =   1
               Left            =   7590
               TabIndex        =   68
               Top             =   3915
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               Alignment       =   2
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
            Begin MSMask.MaskEdBox mskDate 
               Height          =   285
               Index           =   1
               Left            =   9210
               TabIndex        =   11
               Top             =   1290
               Width           =   1545
               _ExtentX        =   2725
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
               Left            =   9210
               TabIndex        =   13
               Top             =   2850
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox MskRepairAt 
               Height          =   285
               Left            =   9210
               TabIndex        =   14
               Top             =   3570
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label Label51 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "สามารถซ่อมได้"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   9210
               TabIndex        =   79
               Top             =   1740
               Width           =   1545
            End
            Begin VB.Label Label59 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "สรุปดัชนีสภาพเครื่องจักรกล"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   300
               Left            =   5010
               TabIndex        =   66
               Top             =   3915
               Width           =   1920
            End
            Begin VB.Label Label54 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "สามารถปฏิบัติงานได้"
               ForeColor       =   &H00000000&
               Height          =   225
               Left            =   9240
               TabIndex        =   55
               Top             =   255
               Width           =   1485
            End
            Begin VB.Label Label53 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "ควรซ่อมที่"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   9210
               TabIndex        =   54
               Top             =   3300
               Width           =   1545
            End
            Begin VB.Label Label52 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "ควรจะเตรียมการซ่อม"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   9210
               TabIndex        =   53
               Top             =   2535
               Width           =   1545
            End
            Begin VB.Label Label49 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "หยุดปฏิบัติงานตั้งแต่"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   9210
               TabIndex        =   51
               Top             =   1020
               Width           =   1545
            End
         End
         Begin VB.Shape Shape 
            BackColor       =   &H00E0E0E0&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00E8EFE0&
            FillStyle       =   0  'Solid
            Height          =   4335
            Left            =   45
            Top             =   465
            Width           =   11310
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   11070
         Picture         =   "frmEMSS451.frx":234C
         Style           =   1  'Graphical
         TabIndex        =   41
         TabStop         =   0   'False
         Top             =   510
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   9480
         TabIndex        =   0
         Top             =   180
         Width           =   1530
         _ExtentX        =   2699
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
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1485
         Left            =   135
         TabIndex        =   30
         Top             =   150
         Width           =   11310
         Begin EMS.ComboSelect cboDriverName 
            Height          =   315
            Left            =   8820
            TabIndex        =   81
            Top             =   1125
            Width           =   2490
            _ExtentX        =   4392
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
         Begin VB.Frame fraOption 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทการตรวจสภาพ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   735
            Left            =   1620
            TabIndex        =   77
            Top             =   0
            Width           =   2925
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ตรวจสภาพหลังซ่อมปรับปรุงสภาพ"
               Height          =   225
               Index           =   1
               Left            =   90
               TabIndex        =   3
               Top             =   450
               Width           =   2685
            End
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ตรวจสภาพทั่วไป"
               Height          =   195
               Index           =   0
               Left            =   90
               TabIndex        =   2
               Top             =   240
               Width           =   1575
            End
         End
         Begin VB.CheckBox ChkOpt 
            BackColor       =   &H00D1F1F0&
            Height          =   330
            Left            =   11025
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   735
            Width           =   285
         End
         Begin EMS.SmartTextBox txtMile 
            Height          =   315
            Left            =   9360
            TabIndex        =   5
            Top             =   735
            Width           =   1200
            _ExtentX        =   2117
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
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   7455
            TabIndex        =   75
            TabStop         =   0   'False
            Top             =   1125
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   10935
            TabIndex        =   73
            TabStop         =   0   'False
            Top             =   15
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2895
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   740
            Width           =   375
         End
         Begin EMS.SmartTextBox txtTypeMachine 
            Height          =   315
            Left            =   3315
            TabIndex        =   31
            Top             =   750
            Width           =   2670
            _ExtentX        =   4710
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
         Begin EMS.SmartTextBox txtBrand 
            Height          =   315
            Left            =   6720
            TabIndex        =   33
            Top             =   750
            Width           =   1815
            _ExtentX        =   3201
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
         Begin EMS.SmartTextBox txtCasscic 
            Height          =   315
            Left            =   4275
            TabIndex        =   35
            Top             =   1125
            Width           =   1710
            _ExtentX        =   3016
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
         Begin EMS.SmartTextBox txtMotor 
            Height          =   315
            Left            =   1635
            TabIndex        =   37
            Top             =   1125
            Width           =   1335
            _ExtentX        =   2355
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   6720
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   375
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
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
         Begin MSMask.MaskEdBox MskMachine 
            Height          =   330
            Left            =   1635
            TabIndex        =   4
            Top             =   750
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   285
            Index           =   0
            Left            =   9360
            TabIndex        =   1
            Top             =   390
            Width           =   1500
            _ExtentX        =   2646
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   285
            Left            =   6720
            TabIndex        =   6
            Top             =   1125
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblUnitMeter 
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   10230
            TabIndex        =   80
            Top             =   750
            Width           =   465
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เสีย "
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   10575
            TabIndex        =   46
            Top             =   780
            Width           =   405
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขมิเตอร์ "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   8565
            TabIndex        =   42
            Top             =   780
            Width           =   735
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "พนักงานขับ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7950
            TabIndex        =   40
            Top             =   1140
            Width           =   885
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ SD7"
            ForeColor       =   &H000000FF&
            Height          =   240
            Left            =   7440
            TabIndex        =   71
            Top             =   90
            Width           =   1845
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จัดทำ "
            ForeColor       =   &H00FF0000&
            Height          =   240
            Left            =   8460
            TabIndex        =   70
            Top             =   390
            Width           =   885
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   300
            Left            =   5115
            TabIndex        =   49
            Top             =   420
            Width           =   1545
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องยนต์"
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   -285
            TabIndex        =   39
            Top             =   1170
            Width           =   1860
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "อยู่ที่ "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   5775
            TabIndex        =   38
            Top             =   1170
            Width           =   915
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขคัชซีส์ "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2340
            TabIndex        =   36
            Top             =   1170
            Width           =   1860
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   -210
            TabIndex        =   34
            Top             =   780
            Width           =   1815
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ-รุ่น "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6045
            TabIndex        =   32
            Top             =   810
            Width           =   675
         End
      End
   End
End
Attribute VB_Name = "frmEMSS451"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS451"
Private Const SCREEN_ID = "EMSS451"
Private Const TITLE_NAME = "การตรวจสภาพเครื่องจักรกล"

Private Const F_WIDTH = 11220
Private Const F_HEIGHT = 4290
Private Const F_TOP = 390
Private Const F_LEFT = 90

Private Const MAIN_WIDTH = 11560
Private Const MAIN_HEIGHT = 6765
Private Const MAIN_TOP = -60
Private Const MAIN_LEFT = 90

Private Const FBUTTOM_WIDTH = 11445
Private Const FBUTTOM_HEIGHT = 360
Private Const FBUTTOM_TOP = 6740
Private Const FBUTTOM_LEFT = 210

Private Const FUSR_WIDTH = 11310
Private Const FUSR_HEIGHT = 360
Private Const FUSR_TOP = 6375
Private Const FUSR_LEFT = 35

Private Const VIEW_WIDTH = 10995
Private Const VIEW_HEIGHT = 4095
Private Const VIEW_TOP = 135
Private Const VIEW_LEFT = 90

Private Const FRA2_1_WIDTH = 11070
Private Const FRA2_1_HEIGHT = 5085
Private Const FRA2_1_TOP = 0
Private Const FRA2_1_LEFT = 0

Private Const FRA2_2_WIDTH = 11160
Private Const FRA2_2_HEIGHT = 4110
Private Const FRA2_2_TOP = 0
Private Const FRA2_2_LEFT = 0

Private Const FRA2_3_WIDTH = 11025
Private Const FRA2_3_HEIGHT = 5820
Private Const FRA2_3_TOP = 0
Private Const FRA2_3_LEFT = 0

Private Const SHAPE_WIDTH = 11310
Private Const SHAPE_HEIGHT = 4335
Private Const SHAPE_TOP = 375
Private Const SHAPE_LEFT = 45

Private Const FRA_BACK_WIDTH = 11355
Private Const FRA_BACK_HEIGHT = 4785
Private Const FRA_BACK_TOP = 1590
Private Const FRA_BACK_LEFT = 90


Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode

Private mCGridExSystem As CGridEX
Private mCArraySystem As CGrdArray

Private mCGridExSum As CGridEX
Private mCArraySum As CGrdArray
'##########################################

Private Const CONST_COUNT_SYSTEM_GRD_SYS = 11
Private Const CONST_SYSTEM_GRD_SYS = 0   'รหัสระบบ
Private Const CONST_DETAIL_GRD_SYS = 1  'ชื่ระบบ
Private Const CONST_INDEX_GRD_SYS = 2   'ดัชนี
Private Const CONST_REPAIR_GRD_SYS = 3  'การซ่อม
Private Const CONST_HIDE_SYSTEM_ID_SYS = 4  'ID ระบบ
Private Const CONST_HIDE_REPAIR_ID_SYS = 5  'ID การซ่อม
Private Const CONST_HIDE_REPAIR_CODE_GRD_SYS = 6  'ซ่อนการซ่อม
Private Const CONST_HIDE_INDEX_GRD_SYS = 7  'ซ่อน ดัชนี
Private Const CONST_HIDE_SUM_REPAIR_GRD_SYS = 8  'ซ่อน ประเมินการซ่อม
Private Const CONST_HIDE_SYSTEM_LEVEL_GRD_SYS = 9  'ซ่อน  1=ระบบใหญ่ 2= ระบบย่อย
Private Const CONST_HIDE_REF_SYSTEM_ID_GRD_SYS = 10  'ซ่อน  Reference system Id

'#####################################################
Private Const CONST_COUNT_SUM_GRD_SUM = 7
Private Const CONST_SYSTEM_CODE_GRD_SUM = 0  'รหัสระบบ
Private Const CONST_DETAIL_GRD_SUM = 1  'ชื่ระบบ
Private Const CONST_INDEX_GRD_SUM = 2  'ดัชนี
Private Const CONST_REPAIR_CODE_GRD_SUM = 3  'การซ่อม
Private Const CONST_SUM_REPAIR_GRD_SUM = 4  'ประเมินการซ่อม
Private Const CONST_HIDE_REPAIR_ID_SUM = 5  'ID การซ่อม
Private Const CONST_HIDE_SYSTEM_ID_GRD_SUM = 6  'รหัสระบบ

'#################################################
Private Const CONST_COUNT_WEIGHT = 2
Private Const CONST_SYSTEM_ID_WEI = 0  'รหัสระบบ
Private Const CONST_WEIGHT_WEI = 1  ' ถ่วงน้ำหนัก

'#################################################
Private Const CONST_COUNT_INDICATOR = 4
Private Const CONST_EQ_IND_ID_INDICATOR = 0  'ดัชนีสภาพ
Private Const CONST_EFFICIENCY_FROM_INDICATOR = 1  ' ประสิทธิภาพจาก
Private Const CONST_EFFICIENCY_TO_INDICATOR = 2  ' ประสิทธิภาพถึง
Private Const CONST_EFFICIENCY_AVG_INDICATOR = 3  ' ประสิทธิภาพเฉลี่ย

Private mEDocNo As String

Private Type Repair_Type
   REPAIR_TYPE_ID As String
   REPAIR_TYPE_CODE As String
   REPAIR_TYPE_NAME As String
End Type

Private Enum enumTypeEditType
   EditNone = 1
   EditText = 2
End Enum

Private mArRepairType() As Repair_Type
Private mCheckLockMeter As Boolean


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim errcode As Long

   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   mCArraySystem.Clear
   mCArraySum.Clear
   Call Change_EditType(EditText)
   mCGridExSum.Rebind
   mCGridExSystem.Rebind
'   If mCheckLockMeter Then
'      txtMile.Locked = True
'      txtMile.TabStop = False
'   End If
   mLock.UnlockUI
   If txtDocNo.Enabled Then txtDocNo.SetFocus
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnEdit As Boolean
   Dim errcode As Long
   
   If mScreenMode.Mode = Edit Then blnEdit = True Else blnEdit = False
      mScreenMode.Mode = Initial
      Call bSetUI(mScreenMode.Mode)
      Call mCArraySystem.Clear
      Call mCGridExSystem.Rebind
      Call mCArraySum.Clear
      Call mCGridExSum.Rebind
   If blnEdit Then
      txtDocNo.Text = mEDocNo
      If Not LoadData(errcode, "E", mEDocNo) Then GoTo BEFORE_EXIT
      Call Enable_Master(errcode)
   Else
      txtDocNo.Text = ""
   End If
   mLock.UnlockUI
   If txtDocNo.Enabled Then txtDocNo.SetFocus
   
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate(index))
If mskDate(index).Text <> gConstMskDate Then
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDate(index).SetFocus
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

Private Sub cmdDateCheck_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDateCheck)
If mskDateCheck.Text <> gConstMskDate Then
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDateCheck.SetFocus
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateCheck_Click")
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

If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMode.Mode = Initial
Call bSetUI(mScreenMode.Mode)
Call mCArraySystem.Clear
Call mCGridExSystem.DataClear
Call mCGridExSystem.Rebind
Call mCArraySum.Clear
Call mCGridExSum.DataClear
Call mCGridExSum.Rebind
txtDocNo.Text = ""
mLock.UnlockUI
If txtDocNo.Enabled Then txtDocNo.SetFocus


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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenMode.Mode = Edit
   Call bSetUI(mScreenMode.Mode)
   mEDocNo = txtDocNo.Text
   If mCheckLockMeter Then
      txtMile.Locked = True
      txtMile.TabStop = False
   End If
   Call Change_EditType(EditText)
   mCGridExSystem.Rebind
   mCGridExSum.Rebind
   mLock.UnlockUI
   If txtDocNo.Enabled Then txtDocNo.SetFocus
   
   
   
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

Private Sub cmdFind_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If index = 0 Then
      Call ShowPopUpDocNo(index)   ' เลขที่ จน 2
   ElseIf index = 1 Then
      Call ShowPopUpMachine
   ElseIf index = 2 Then
      Call ShowPopUpOrg_Addresss(MskAddress)
   ElseIf index = 3 Then
      Call ShowPopUpOrg_Addresss(MskRepairAt)
   End If
   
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

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
   Dim sMachine As String
   
   'frmEMSS_301.gCase = gConstCaseE5
   frmEMSS_301.OwnerOrg = True
   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
               
      sMachine = frmEMSS_301.gDOH_NO
      MskMachine.Text = sMachine
      Unload frmEMSS_301
      mLock.UnlockUI
      If MskMachine.Enabled Then MskMachine.SetFocus
      SendKeys "{ENTER}"
   End If
   

BEFORE_EXIT:
   Unload frmEMSS_301
   Exit Sub
ErrHandle:
   Unload frmEMSS_301
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

If mskAd.name = MskAddress.name Then  ' ที่อยู่
   frm.gAMPHUR_LEVEL = "Y"
Else ' ซ่อมที่
   frm.gAMPHUR_LEVEL = "N"
End If
frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS803
frm.gStatus = FLAG_Y
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gOrg_ID
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Validate_Data = False
Dim sOrgCode As String, sOrgSubCode As String

If Trim$(txtDocNo.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ SD7"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtDocNo.SetFocus
   GoTo BEFORE_EXIT
End If

If mskDate(0).Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จัดทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   mskDate(0).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date_MaskEd(mskDate(0), "วันที่จัดทำ", True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Not OptType(0).value And Not OptType(1).value Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ประเภทการตรวสภาพ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

'Call CalBudget_Year(mskDate(0))

If Trim$(txtYear.Text) = "" Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ประจำปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) < 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
End If


If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
   GoTo BEFORE_EXIT
Else
   If Not GetMachine_No(True) Then
      mLock.UnlockUI
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtMile.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขมิเตอร์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtMile.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not CheckNumberFloating(txtMile.Text, "999999999") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เลขมิเตอร์", " [ตัวเลขไม่เกิน 9 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMile.SetFocus
      GoTo BEFORE_EXIT
   End If
End If
 
If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
End If
If Not Validate_MskOrgAddress(MskAddress, True, "อยู่ที่") Then
   mLock.UnlockUI
   If MskAddress.Enabled Then MskAddress.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetOrg_ID(MskAddress, "อยู่ที่") Then
      mLock.UnlockUI
      If MskAddress.Enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If grdSummary.ItemCount = 0 Or Trim$(txtIndex(0).Text) = "" Then
   Call GetResMsg(0, "กรุณากรอกข้อมูลดัชนีและคำนวณดัชนีสภาพ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   GoTo BEFORE_EXIT
End If

If Not Validate_Date_MaskEd(mskDate(1), "หยุดปฎิบัติงานตั้งแต่", False) Then
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   If mskDate(1).Visible And mskDate(1).Enabled Then mskDate(1).SetFocus
   GoTo BEFORE_EXIT
End If

If Not Validate_Date_MaskEd(mskDate(2), "ควรจะเตรียมการซ่อม", False) Then
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   If mskDate(2).Visible And mskDate(2).Enabled Then mskDate(2).SetFocus
   GoTo BEFORE_EXIT
End If


If MskRepairAt.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskRepairAt.Text, sOrgCode, sOrgSubCode)
   MskRepairAt.Text = sOrgCode & "-" & sOrgSubCode
End If

If Not Validate_MskOrgAddress(MskRepairAt, False, "ควรซ่อมที่") Then
   mLock.UnlockUI
   Call stbDetail_Click(0)
   Call stbDetail.Click_Tab(0)
   If MskRepairAt.Visible And MskRepairAt.Enabled Then MskRepairAt.SetFocus
   GoTo BEFORE_EXIT
Else
   If MskRepairAt.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskRepairAt, "ควรซ่อมที่") Then
         mLock.UnlockUI
         Call stbDetail_Click(0)
         Call stbDetail.Click_Tab(0)
         If MskRepairAt.Visible And MskRepairAt.Enabled Then MskRepairAt.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

  
If Not Validate_Date_MaskEd(mskDateCheck, "ตรวจสภาพวันที่", True) Then
   mLock.UnlockUI
   Call stbDetail_Click(1)
   Call stbDetail.Click_Tab(1)
   If mskDateCheck.Visible And mskDateCheck.Enabled Then mskDateCheck.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(cboEvaluateName.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ลงชื่อผู้ตรวจสภาพ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   Call stbDetail_Click(1)
   Call stbDetail.Click_Tab(1)
   If cboEvaluateName.Visible And cboEvaluateName.Enabled Then cboEvaluateName.SetFocus
   GoTo BEFORE_EXIT
End If


Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo(ByVal index As Integer)
On Error GoTo ErrHandle

Dim sDOC_NO As String
Dim errcode As Long
Dim FrmPopUp As frmEMSS451s

Set FrmPopUp = New frmEMSS451s
 ' เลขที่ SD7
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sDOC_NO = FrmPopUp.gDOC_NO
   Unload FrmPopUp
   Call bSetUI(mScreenMode.Mode)
   txtDocNo.Text = sDOC_NO
   Screen.MousePointer = 11
   Me.MousePointer = 11
   If Not LoadData(errcode, "S", sDOC_NO) Then GoTo BEFORE_EXIT
   Call Enable_Master(errcode)
Else
   Unload FrmPopUp
End If



BEFORE_EXIT:
   Screen.MousePointer = 0
   Me.MousePointer = 0
   Exit Sub
ErrHandle:
   Screen.MousePointer = 0
   Me.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub GetDataDetail(ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sData  As String
Dim i, RowCount As Long
Dim pDataSystem() As String
Dim pDataSum() As String
Dim sSystem As String

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
RowCount = Val(sData)
ReDim pDataSystem(CONST_COUNT_SYSTEM_GRD_SYS - 1) As String
ReDim pDataSum(CONST_COUNT_SUM_GRD_SUM - 1) As String

For i = 0 To RowCount - 1
   sSystem = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_LEVEL", i)
   pDataSystem(CONST_HIDE_SYSTEM_LEVEL_GRD_SYS) = sSystem
   pDataSystem(CONST_HIDE_REF_SYSTEM_ID_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "REF_EQ_SYSTEM_ID", i)
   pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)

   If Trim$(sSystem) = "1" Then  ' ระบบใหญ่
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = SASDGetValue_Array(gSASc, rcode, "REPAIR_TYPE_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "REPAIR_TYPE_CODE", i)
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_IND_D_ID", i)
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = Format_Number(SASDGetValue_Array(gSASc, rcode, "AMOUNT", i), 2, False)

      If Trim$(pDataSystem(CONST_HIDE_REPAIR_ID_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      If Trim$(pDataSystem(CONST_HIDE_INDEX_GRD_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""

      pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = pDataSystem(CONST_SYSTEM_GRD_SYS)
      pDataSum(CONST_DETAIL_GRD_SUM) = pDataSystem(CONST_DETAIL_GRD_SYS)
      pDataSum(CONST_INDEX_GRD_SUM) = pDataSystem(CONST_HIDE_INDEX_GRD_SYS)
      pDataSum(CONST_REPAIR_CODE_GRD_SUM) = pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS)
      pDataSum(CONST_SUM_REPAIR_GRD_SUM) = pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS)
      pDataSum(CONST_HIDE_REPAIR_ID_SUM) = pDataSystem(CONST_HIDE_REPAIR_ID_SYS)
      pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = pDataSystem(CONST_HIDE_SYSTEM_ID_SYS)

      mCArraySystem.Add pDataSystem
      mCArraySum.Add pDataSum

   Else ' ระบบย่อย
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = ""
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_IND_D_ID", i)
      pDataSystem(CONST_REPAIR_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "REPAIR_TYPE_CODE", i)
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = SASDGetValue_Array(gSASc, rcode, "REPAIR_TYPE_ID", i)
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = ""

      If Trim$(pDataSystem(CONST_HIDE_REPAIR_ID_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      If Trim$(pDataSystem(CONST_INDEX_GRD_SYS)) = gConst_INDEX_NOT_USED Then pDataSystem(CONST_INDEX_GRD_SYS) = ""

      mCArraySystem.Add pDataSystem

   End If

Next


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataDetail")
   err.Raise gErrhandler.LastErrNo, "GetDataDetail", gErrhandler.LastErrMsg
End Sub

Private Function AddVarMaster(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle

Dim in_SD7_ID As String, in_ORG_ID As String, in_DOC_NO As String
Dim in_SD7_TYPE As String, in_DOC_DATE As String, in_BUDGET_YEAR As String
Dim in_DOH_ID As String, in_ORG_ID_OPERATE As String, in_DRIVER_NAME As String
Dim in_METER As String, in_FLAG_METER_DAMAGE As String, in_FLAG_CAN_OPERATE As String
Dim in_OPERATE_STOP_DATE As String, in_FLAG_CAN_REPAIR As String, in_REPAIR_DATE As String
Dim in_ORG_ID_REPAIR As String, in_SUM_AMOUNT As String, in_EQ_IND_ID As String
Dim in_EQ_IND_DATE As String, in_EVALUATE_NAME As String, in_REMARK As String
Dim in_FLAG_CONFIRM As String, in_USERNAME As String
Dim in_ENGINE_NUM As String, in_CHASSIS_NUM As String
AddVarMaster = False
If mScreenMode.Mode <> Add Then
   in_SD7_ID = Trim$(txtDocNo.tag)
End If
in_FLAG_CONFIRM = "N"
in_BUDGET_YEAR = Trim$(txtYear.Text)
in_DOH_ID = Trim$(MskMachine.tag)
in_ENGINE_NUM = Trim$(txtMotor.Text)
in_CHASSIS_NUM = Trim$(txtCasscic.Text)
If OptType(0).value Then in_SD7_TYPE = gConstEVALUATE_TYPE_GENERAL Else in_SD7_TYPE = gConstEVALUATE_TYPE_MAJOR_REPAIR
in_DOC_NO = Trim$(txtDocNo.Text)
in_ORG_ID_OPERATE = Trim$(MskAddress.tag)
in_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
in_DRIVER_NAME = Trim$(cboDriverName.Text)
in_METER = Format_Number(txtMile.Text, 0, False)
If ChkOpt.value = CHK_TRUE Then in_FLAG_METER_DAMAGE = "Y" Else in_FLAG_METER_DAMAGE = "N"
If mskDateCheck.Text = gConstMskDate Then in_EQ_IND_DATE = "" Else in_EQ_IND_DATE = DateDMY2YMD(mskDateCheck.Text)
in_EVALUATE_NAME = Trim$(cboEvaluateName.Text)
in_REMARK = Trim$(txtRemark.Text)
in_EQ_IND_ID = Trim$(txtIndex(0).Text)
in_SUM_AMOUNT = Format_Number(txtIndex(1).Text, 2, False)
If CboSelect(0).listindex = 0 Then
   in_FLAG_CAN_OPERATE = "Y"
ElseIf CboSelect(0).listindex = 1 Then
   in_FLAG_CAN_OPERATE = "N"
Else
   in_FLAG_CAN_OPERATE = ""
End If
If mskDate(1).Text = gConstMskDate Then in_OPERATE_STOP_DATE = "" Else in_OPERATE_STOP_DATE = DateDMY2YMD(mskDate(1).Text)
If CboSelect(1).listindex = 0 Then
   in_FLAG_CAN_REPAIR = "Y"
ElseIf CboSelect(1).listindex = 1 Then
   in_FLAG_CAN_REPAIR = "N"
Else
   in_FLAG_CAN_REPAIR = ""
End If
If mskDate(2).Text = gConstMskDate Then in_REPAIR_DATE = "" Else in_REPAIR_DATE = DateDMY2YMD(mskDate(2).Text)
If Trim$(MskRepairAt.Text) <> gConstOrgAddressFormat Then
   in_ORG_ID_REPAIR = Trim$(MskRepairAt.tag)
End If

If mScreenMode.Mode <> Add Then
   If Not SASDAddVar(gSASc, pSASD, "SD7_ID", in_SD7_ID) Then GoTo BEFORE_EXIT
Else
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ENGINE_NUM", in_ENGINE_NUM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CHASSIS_NUM", in_CHASSIS_NUM) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_CONFIRM", in_FLAG_CONFIRM) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SD7_TYPE", in_SD7_TYPE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID_OPERATE", in_ORG_ID_OPERATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DRIVER_NAME", in_DRIVER_NAME) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "METER", in_METER) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_METER_DAMAGE", in_FLAG_METER_DAMAGE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_IND_DATE", in_EQ_IND_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_IND_ID", in_EQ_IND_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SUM_AMOUNT", in_SUM_AMOUNT) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_CAN_OPERATE", in_FLAG_CAN_OPERATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "OPERATE_STOP_DATE", in_OPERATE_STOP_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_CAN_REPAIR", in_FLAG_CAN_REPAIR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPAIR_DATE", in_REPAIR_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID_REPAIR", in_ORG_ID_REPAIR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EVALUATE_NAME", in_EVALUATE_NAME) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT


AddVarMaster = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarMaster")
   err.Raise gErrhandler.LastErrNo, "AddVarMaster", gErrhandler.LastErrMsg
End Function

Private Function AddVarDetail(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim in_EQ_SYSTEM_ID As String, in_EQ_IND_D_ID As String
Dim in_REPAIR_TYPE_ID As String, in_AMOUNT As String, sSysTem_Level As String
Dim i, lngRowCount As Long
Dim lngResult As Long
AddVarDetail = False
lngRowCount = 0
For i = 1 To mCArraySystem.ItemCount
   sSysTem_Level = Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS))
   If sSysTem_Level = "1" Then  'ระบบใหญ่
      lngResult = mCArraySum.FindItem(CONST_HIDE_SYSTEM_ID_GRD_SUM, Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_ID_SYS)))
      If lngResult <> 0 Then
         in_EQ_IND_D_ID = Trim$(mCArraySum.data(lngResult, CONST_INDEX_GRD_SUM))
         in_AMOUNT = Format_Number(Trim$(mCArraySum.data(lngResult, CONST_SUM_REPAIR_GRD_SUM)), 2, False)
         in_EQ_SYSTEM_ID = Trim$(mCArraySum.data(lngResult, CONST_HIDE_SYSTEM_ID_GRD_SUM))
         in_REPAIR_TYPE_ID = Trim$(mCArraySum.data(lngResult, CONST_HIDE_REPAIR_ID_SUM))
      End If
   Else 'ระบบย่อย
      in_EQ_SYSTEM_ID = Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_ID_SYS))
      in_REPAIR_TYPE_ID = Trim$(mCArraySystem.data(i, CONST_HIDE_REPAIR_ID_SYS))
      in_EQ_IND_D_ID = Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS))
      in_AMOUNT = Format_Number(0, 2, False)
   End If
   
   If Not SASDAddVar_Array(gSASc, pSASD, "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "REPAIR_TYPE_ID", in_REPAIR_TYPE_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EQ_IND_D_ID", in_EQ_IND_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "AMOUNT", in_AMOUNT, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1
  
Next

If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT

AddVarDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarDetail")
   err.Raise gErrhandler.LastErrNo, "AddVarDetail", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim mServiceName As String
Update_ToDB = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not AddVarMaster(pSASD) Then GoTo BEFORE_EXIT
If Not AddVarDetail(pSASD) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
mServiceName = "E4_UpdEquipEvaluate"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_INVALID_PRECONDITION Or Val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim mServiceName As String
Insert_ToDB = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not AddVarMaster(pSASD) Then GoTo BEFORE_EXIT
If Not AddVarDetail(pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

mServiceName = "E4_InsEquipEvaluate"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_INVALID_PRECONDITION Or Val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub GetData(ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim sSp_id As String


txtDocNo.tag = SASDGetValue(gSASc, rcode, "SD7_ID")
sFlag = SASDGetValue(gSASc, rcode, "SD7_TYPE")
If sFlag = gConstEVALUATE_TYPE_GENERAL Then
   OptType(0).value = True
ElseIf sFlag = gConstEVALUATE_TYPE_MAJOR_REPAIR Then
   OptType(1).value = True
Else
   OptType(0).value = False: OptType(1).value = False
End If

sFlag = SASDGetValue(gSASc, rcode, "FLAG_CONFIRM")
If OptType(1).value Then
   If sFlag = FLAG_Y Then OptType(1).tag = FLAG_Y Else OptType(1).tag = FLAG_N
Else
   OptType(1).tag = FLAG_N
End If

txtYear.Text = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
sMskDate = SASDGetValue(gSASc, rcode, "DOC_DATE")
If sMskDate <> "" Then
   mskDate(0).Text = ThaiDate(sMskDate, True)
End If
MskMachine.Text = Format_Machine(SASDGetValue(gSASc, rcode, "DOH_NO"))
txtTypeMachine.Text = SASDGetValue(gSASc, rcode, "DOH_NAME")
txtBrand.Text = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME") & "/" & SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
txtMile.Text = SASDGetValue(gSASc, rcode, "METER")
sSp_id = SASDGetValue(gSASc, rcode, "SP_ID")
mCheckLockMeter = False
If Val(sSp_id) = 1 Then
   lblUnitMeter.Caption = "ช.ม."
   txtMile.Locked = False
   txtMile.TabStop = True
ElseIf Val(sSp_id) = 3 Then
   lblUnitMeter.Caption = "กม."
   txtMile.Locked = False
   txtMile.TabStop = True
Else
   txtMile.Text = "0"
   lblUnitMeter.Caption = "วัน"
   mCheckLockMeter = True
   txtMile.Locked = True
   txtMile.TabStop = False
End If
sFlag = SASDGetValue(gSASc, rcode, "FLAG_METER_DAMAGE")
If sFlag = FLAG_Y Then ChkOpt.value = CHK_TRUE Else ChkOpt.value = CHK_FALSE
txtMotor.Text = SASDGetValue(gSASc, rcode, "ENGINE_NUM")
txtCasscic.Text = SASDGetValue(gSASc, rcode, "CHASSIS_NUM")
MskAddress.Text = Format_OrgAddress(SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE_OPERATE"))
MskAddress.tag = SASDGetValue(gSASc, rcode, "ORG_ID_OPERATE")
cboDriverName.Text = SASDGetValue(gSASc, rcode, "DRIVER_NAME")
txtIndex(0).Text = SASDGetValue(gSASc, rcode, "EQ_IND_ID")
txtIndex(1).Text = Format_Number(SASDGetValue(gSASc, rcode, "SUM_AMOUNT"), 2, True)
sFlag = SASDGetValue(gSASc, rcode, "FLAG_CAN_OPERATE")
If sFlag = FLAG_Y Then
   CboSelect(0).listindex = 0
ElseIf sFlag = FLAG_N Then
   CboSelect(0).listindex = 1
Else
   CboSelect(0).listindex = 2
End If

sMskDate = ThaiDate(SASDGetValue(gSASc, rcode, "OPERATE_STOP_DATE"), True)
If sMskDate <> "" Then mskDate(1).Text = sMskDate Else mskDate(1).Text = gConstMskDate

sFlag = SASDGetValue(gSASc, rcode, "FLAG_CAN_REPAIR")
If sFlag = FLAG_Y Then
   CboSelect(1).listindex = 0
ElseIf sFlag = FLAG_N Then
   CboSelect(1).listindex = 1
Else
   CboSelect(1).listindex = 2
End If

sMskDate = ThaiDate(SASDGetValue(gSASc, rcode, "REPAIR_DATE"), True)
If sMskDate <> "" Then mskDate(2).Text = sMskDate Else mskDate(2).Text = gConstMskDate

MskRepairAt.Text = Format_OrgAddress(SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE_REPAIR"))
MskRepairAt.tag = SASDGetValue(gSASc, rcode, "ORG_ID_REPAIR")

sMskDate = ThaiDate(SASDGetValue(gSASc, rcode, "EQ_IND_DATE"), True)
If sMskDate <> "" Then mskDateCheck.Text = sMskDate Else mskDateCheck.Text = gConstMskDate
txtRemark.Text = SASDGetValue(gSASc, rcode, "REMARK")
cboEvaluateName.Text = SASDGetValue(gSASc, rcode, "EVALUATE_NAME")
sUsrCreate = SASDGetValue(gSASc, rcode, "CREATE_USER")
sUsrCreateDate = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
sUsrUpdate = SASDGetValue(gSASc, rcode, "UPDATE_USER")
sUsrUpdateDate = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
txtUsrCreate.Text = sUsrCreate
txtUsrDate.Text = ThaiDate(sUsrCreateDate)
txtUsrUpdate.Text = sUsrUpdate
txtUsrUpdateDate.Text = ThaiDate(sUsrUpdateDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub


Private Function LoadDataSystem(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pDataSystem() As String
Dim mServiceName As String
Dim inEQ_TypeCode As String
Dim i As Long
Dim sSystem As String
LoadDataSystem = False
mCArraySystem.Clear
mCArraySum.Clear

inEQ_TypeCode = mID$(MskMachine.Text, 1, 2)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", inEQ_TypeCode) Then GoTo BEFORE_EXIT

mServiceName = "E8_LstEquipSystemJN2"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, "ระบบ", mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_DATA_NOT_FOUND Then
   errcode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found, "ระบบ"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, "ระบบ", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
RowCount = Val(sData)
ReDim pDataSystem(CONST_COUNT_SYSTEM_GRD_SYS - 1) As String

For i = 0 To RowCount - 1
   sSystem = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_LEVEL", i)
   pDataSystem(CONST_HIDE_SYSTEM_LEVEL_GRD_SYS) = sSystem
   pDataSystem(CONST_HIDE_REF_SYSTEM_ID_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "REF_EQ_SYSTEM_ID", i)
   pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
   
   If Trim$(sSystem) = "1" Then  ' ระบบใหญ่
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = ""
     
      mCArraySystem.Add pDataSystem
      
   Else ' ระบบย่อย
      'pDataSystem(CONST_SYSTEM_GRD_SYS) = ""
      pDataSystem(CONST_DETAIL_GRD_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i)
      pDataSystem(CONST_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SYSTEM_ID_SYS) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
      pDataSystem(CONST_HIDE_REPAIR_ID_SYS) = ""
      pDataSystem(CONST_HIDE_INDEX_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_SUM_REPAIR_GRD_SYS) = ""
      pDataSystem(CONST_HIDE_REPAIR_CODE_GRD_SYS) = ""
      
      mCArraySystem.Add pDataSystem
      
   End If
     
Next


mCGridExSystem.Rebind
mCGridExSum.Rebind
Call CheckScroll_GrdSystem
Call CheckScroll_GrdSum

LoadDataSystem = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSystem")
   err.Raise gErrhandler.LastErrNo, "LoadDataSystem", gErrhandler.LastErrMsg
End Function


Private Function LoadData(ByRef errcode As Long, ByVal sServiceType As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim mServiceName As String
Dim i As Long
LoadData = False
mCArraySystem.Clear
mCArraySum.Clear
mCGridExSystem.Rebind
mCGridExSum.Rebind

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
'If sServiceType = "S" Then
'   If Not SASDAddVar(gSASc, pSASD, "SD7_ID", sCode) Then GoTo BEFORE_EXIT
'Else
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
'End If

mServiceName = "E4_GetEquipEvaluate"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If Val(sData) = RET_DATA_NOT_FOUND Then
   LoadData = True
   errcode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ SD7"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Call GetData(rcode)
Call GetDataDetail(rcode)

Call Change_EditType(EditNone)
mCGridExSystem.Rebind
mCGridExSum.Rebind
Call CheckScroll_GrdSystem
Call CheckScroll_GrdSum


LoadData = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Enable_Master(ByVal errcode As Long)
On Error GoTo ErrHandle

If errcode = ERR_CODE_NO_DATA Or errcode = RET_DATA_NOT_FOUND Then
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdPrint.Visible = True
      cmdSearch.Visible = True
      cmdAdd.Visible = True
      CmdProcess.Visible = False
      CmdProcess.Enabled = False
Else
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = True
      If OptType(1).value And OptType(1).tag = FLAG_Y Then     ' ตรวจสภาพซ่อมใหญ่ และ ปรับปรุงทะเบียนแล้ว
         cmdEdit.Enabled = False
         cmdEdit.Visible = True
         cmdDelete.Enabled = False
         cmdDelete.Visible = True
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         cmdPrint.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdSearch.Visible = True
         CmdProcess.Enabled = False
         CmdProcess.Visible = True
      Else
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdEdit.Visible = True
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         cmdDelete.Visible = True
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         cmdPrint.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdSearch.Visible = True
         If OptType(1).value Then
            CmdProcess.Visible = True
            CmdProcess.Enabled = cBoolTag(CmdProcess.tag)
         End If
      End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF405
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(Trim$(txtDocNo.Text), "DOC_NO")
   
      
   If Not clsReport.Prints(errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim errcode As Long

   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)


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

Private Sub CmdProcess_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sDocNo As String
Dim errcode As Long

sDocNo = Trim$(txtDocNo.Text)
If MsgBox("ต้องการปรับปรุงดัชนีสภาพทะเบียน หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
If Not Confirm_ToDB Then GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call mCArraySystem.Clear
   Call mCGridExSystem.Rebind
   Call mCArraySum.Clear
   Call mCGridExSum.Rebind
   
   txtDocNo.Text = sDocNo
   If Not LoadData(errcode, "E", sDocNo) Then GoTo BEFORE_EXIT
   Call Enable_Master(errcode)
   mLock.UnlockUI
   If txtDocNo.Enabled Then txtDocNo.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdProcess_Click")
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

Dim sDocNo As String
Dim errcode As Long

If Not Validate_Data Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDocNo.Text)
If mScreenMode.Mode = Add Then
   If Not Insert_ToDB Then GoTo BEFORE_EXIT
Else
   If Not Update_ToDB Then GoTo BEFORE_EXIT
End If

mScreenMode.Mode = Initial
Call bSetUI(mScreenMode.Mode)
Call mCArraySystem.Clear
Call mCGridExSystem.Rebind
Call mCArraySum.Clear
Call mCGridExSum.Rebind

txtDocNo.Text = sDocNo
If Not LoadData(errcode, "E", sDocNo) Then GoTo BEFORE_EXIT
Call Enable_Master(errcode)
mLock.UnlockUI
If txtDocNo.Enabled Then txtDocNo.SetFocus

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

Private Function GetMachine_No(Optional ByVal blnNotGetOrgCode As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(7) As String
Dim sDoh_No As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
Dim sSp_id As String
GetMachine_No = False
sMsgThai = "ไม่สามารถเลือกเครื่องจักรกลนี้ได้ เนื่องจาก"

sDoh_No = Trim$(Replace(MskMachine.Text, "-", ""))

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_TASK", gUser.ORG_TASK) Then GoTo BEFORE_EXIT


mServiceName = "E4_GetRepairReqEquip"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If Val(sData) = RET_DATA_NOT_FOUND Then
   txtTypeMachine.Text = "": txtBrand.Text = ""
   txtMotor.Text = "": txtCasscic.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " หมายเลขเครื่องจักรกลในศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) = RET_INVALID_PRECONDITION Or Val(sData) = RET_DUPLICATE_DATA Then
   sMsgThai = sMsgThai & vbNewLine & gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, sMsgThai, , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "DOH_ID")
pData(1) = SASDGetValue(gSASc, rcode, "DOH_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
pData(3) = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
pData(4) = SASDGetValue(gSASc, rcode, "ENGINE_NUM")
pData(5) = SASDGetValue(gSASc, rcode, "CHASSIS_NUM")
pData(6) = SASDGetValue(gSASc, rcode, "ORG_CODE_OWNER") & "-" & SASDGetValue(gSASc, rcode, "ORG_SUBCODE_OWNER")
pData(7) = SASDGetValue(gSASc, rcode, "OWNER_ORG_ID")
sSp_id = SASDGetValue(gSASc, rcode, "SP_ID")

MskMachine.tag = Trim$(pData(0))
txtTypeMachine.Text = pData(1)
txtBrand.Text = pData(2) & "/" & pData(3)
txtMotor.Text = pData(4)
txtCasscic.Text = pData(5)
If Not blnNotGetOrgCode Then
   MskAddress.Text = pData(6)
   MskAddress.tag = pData(7)
End If

mCheckLockMeter = False
If Val(sSp_id) = 1 Then
   lblUnitMeter.Caption = "ช.ม."
   txtMile.Locked = False
   txtMile.TabStop = True
ElseIf Val(sSp_id) = 3 Then
   lblUnitMeter.Caption = "กม."
   txtMile.Locked = False
   txtMile.TabStop = True
Else
   txtMile.Text = "0"
   lblUnitMeter.Caption = "วัน"
   txtMile.Locked = True
   txtMile.TabStop = False
   mCheckLockMeter = True
End If

GetMachine_No = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_No")
   err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpDocNo(0)
   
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

Private Sub cmdState_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call Calculate_Index
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdState_Click")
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

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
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

Private Sub SETUI()
On Error GoTo ErrHandle

 
   fraBackGround.Top = FRA_BACK_TOP: fraBackGround.Left = FRA_BACK_LEFT
   fraBackGround.Height = FRA_BACK_HEIGHT: fraBackGround.width = FRA_BACK_WIDTH
   fraBackGround.BorderStyle = 0
   
   fraMain.Top = MAIN_TOP: fraMain.Left = MAIN_LEFT
   fraMain.Height = MAIN_HEIGHT: fraMain.width = MAIN_WIDTH

   fraButtom.Top = FBUTTOM_TOP: fraButtom.Left = FBUTTOM_LEFT
   fraButtom.Height = FBUTTOM_HEIGHT: fraButtom.width = FBUTTOM_WIDTH

   fraUserDate.Top = FUSR_TOP: fraUserDate.Left = FUSR_LEFT
   fraUserDate.Height = FUSR_HEIGHT: fraButtom.width = FUSR_WIDTH
   
   Shape.Top = SHAPE_TOP: Shape.Left = SHAPE_LEFT
   Shape.Height = SHAPE_HEIGHT: Shape.width = SHAPE_WIDTH
   
   fra1.Top = F_TOP: fra1.Left = F_LEFT
   fra1.Height = F_HEIGHT: fra1.width = F_WIDTH
   fra1.BorderStyle = 0
   
'   fra2.Top = F_TOP: fra2.Left = F_LEFT
'   fra2.Height = F_HEIGHT: fra2.Width = F_WIDTH
'   fra2.BorderStyle = 0
   
   fra3.Top = F_TOP: fra3.Left = F_LEFT
   fra3.Height = F_HEIGHT: fra3.width = F_WIDTH
   fra3.BorderStyle = 0
   
'   VSViewPort1.Top = VIEW_TOP: VSViewPort1.Height = VIEW_HEIGHT
'   VSViewPort1.Width = VIEW_WIDTH: VSViewPort1.Left = VIEW_LEFT
'   VSViewPort1.VirtualHeight = 15000
'   VSViewPort1.VirtualWidth = 10000
'   fra2_1.BorderStyle = 0
'   fra2_2.BorderStyle = 0
'   fra2_3.BorderStyle = 0
 '  fraCaption.BorderStyle = 0
   
'   fra2_1.Top = FRA2_1_TOP: fra2_1.Left = FRA2_1_LEFT
'   fra2_1.Width = FRA2_1_WIDTH: fra2_1.Height = FRA2_1_HEIGHT
'
'   fra2_2.Top = FRA2_2_TOP: fra2_2.Left = FRA2_2_LEFT
'   fra2_2.Width = FRA2_2_WIDTH: fra2_2.Height = FRA2_2_HEIGHT
'
'   fra2_3.Top = FRA2_3_TOP: fra2_3.Left = FRA2_3_LEFT
'   fra2_3.Width = FRA2_3_WIDTH: fra2_3.Height = FRA2_3_HEIGHT
'
'   fra2_2.Top = fra2_1.Top + 5085
'   fra2_3.Top = fra2_2.Top + 4110
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachine.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskMachine.Mask = gConstMachineMask8
   End If
   
   Call stbDetail.AddMenu(" ข้อมูลดัชนีสภาพฯ/ประเมินค่าซ่อม")
   Call stbDetail.AddMenu("ข้อเสนอแนะ")
   stbDetail.ShowMenu

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridSysTem()
On Error GoTo ErrHandle
'grdSystem.เครื่องตัดหญ้าแบบสะพาย

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdSystem, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ดัชนี", 2, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "การซ่อม", 3, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SystemID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RepairID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RepairCode", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "HideIndex", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "HideSumRepair", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SystemLevel", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RefSystemID", 0, jgexAlignLeft, , , False)
m_TotalWidth = 13
   
Call CrateGrid(grdSystem, m_GXColumns, m_TotalWidth, 300)

grdSystem.AllowEdit = True

Set mCGridExSystem = New CGridEX
Set mCArraySystem = New CGrdArray
Call mCArraySystem.init(CONST_COUNT_SYSTEM_GRD_SYS)
Call mCGridExSystem.InitObject(grdSystem, mCArraySystem, , False)

mCGridExSystem.ColumnFormat(CONST_INDEX_GRD_SYS + 1) = cfNumeric
mCGridExSystem.ColumnFormat(CONST_REPAIR_GRD_SYS + 1) = cfUpperCase

'Call mCGridExSystem.Prompt_Add(CONST_INDEX_GRD_SYS + 1)
'Call mCGridExSystem.Prompt_Add(CONST_REPAIR_GRD_SYS + 1)
mCGridExSystem.AutoSortColumn = False
grdSystem.ColumnAutoResize = True


'Call TestData_System
'mCGridExSystem.Rebind
'Call CheckScroll_GrdSystem


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridSysTem")
   err.Raise gErrhandler.LastErrNo, "InitGridSysTem", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridSummary()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdSummary, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนี", 1, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "การซ่อม", 2, jgexAlignCenter, , 1)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ประเมินค่าซ่อม", 3, jgexAlignRight, , 16)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RepairID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SysTemID", 0, jgexAlignLeft, , , False)
m_TotalWidth = 11
   
Call CrateGrid(grdSummary, m_GXColumns, m_TotalWidth, 320)

grdSummary.AllowEdit = True

Set mCGridExSum = New CGridEX
Set mCArraySum = New CGrdArray
Call mCArraySum.init(CONST_COUNT_SUM_GRD_SUM)
Call mCGridExSum.InitObject(grdSummary, mCArraySum, , False)
mCGridExSum.AutoSortColumn = False

mCGridExSum.ColumnFormat(CONST_REPAIR_CODE_GRD_SUM + 1) = cfUpperCase
mCGridExSum.ColumnFormat(CONST_SUM_REPAIR_GRD_SUM + 1) = cfNumberFloat
'Call mCGridExSum.Prompt_Add(CONST_REPAIR_CODE_GRD_SUM + 1)
'Call mCGridExSum.Prompt_Add(CONST_SUM_REPAIR_GRD_SUM + 1)
grdSummary.Columns(CONST_SUM_REPAIR_GRD_SUM + 1).maxLength = 22
grdSummary.ColumnAutoResize = True

'Call TestData_Sum
'mCGridExSum.Rebind
'Call CheckScroll_GrdSum

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridSummary")
   err.Raise gErrhandler.LastErrNo, "InitGridSummary", gErrhandler.LastErrMsg
End Sub


Private Sub CheckScroll_GrdSystem()
On Error GoTo ErrHandle

If grdSystem.ItemCount > 12 Then
   grdSystem.ColumnAutoResize = True
   grdSystem.ContinuousScroll = True
Else
   grdSystem.ColumnAutoResize = False
   grdSystem.ContinuousScroll = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckScroll_GrdSystem")
   err.Raise gErrhandler.LastErrNo, "CheckScroll_GrdSystem", gErrhandler.LastErrMsg
End Sub

Private Sub CheckScroll_GrdSum()
On Error GoTo ErrHandle

If grdSummary.ItemCount > 12 Then
   grdSummary.ColumnAutoResize = True
   grdSummary.ContinuousScroll = True
Else
   grdSummary.ColumnAutoResize = False
   grdSummary.ContinuousScroll = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckScroll_GrdSum")
   err.Raise gErrhandler.LastErrNo, "CheckScroll_GrdSum", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenNo = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdFind(0).tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   CmdProcess.tag = "UPDATE-EQUIP-EVAL"
   
   Call InitForm_Style(Me, , True)
   Call SETUI
   cboDriverName.Clone = gCboOfficer
   cboDriverName.LockLevel = cbsOffice
   
   cboEvaluateName.Clone = gCboOfficer
   cboEvaluateName.LockLevel = cbsOffice
   
   Call InitFormatStyles
   Call LoadCombo
   If Not LoadData_Repair_Code Then GoTo BEFORE_EXIT
   Call InitGridSysTem
   Call InitGridSummary
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   stbDetail.Selected(0) = True
  
   
  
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

Private Sub InitFormatStyles()
On Error GoTo ErrHandle
Dim fscustom As JSFormatStyle

  Set fscustom = grdSystem.FormatStyles.Add("system")
      fscustom.BackColor = &HE2D9BA
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitFormatStyles")
   err.Raise gErrhandler.LastErrNo, "InitFormatStyles", gErrhandler.LastErrMsg
End Sub

Private Sub LoadCombo()
On Error GoTo ErrHandle
Dim i As Integer
'ได้
'ไม่ได้
'""
For i = 0 To CboSelect.UBound
   CboSelect(i).Clear
   CboSelect(i).AddItem "ได้"
   CboSelect(i).AddItem "ไม่ได้"
   CboSelect(i).AddItem ""
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCombo")
   err.Raise gErrhandler.LastErrNo, "LoadCombo", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   If Not mCGridExSystem Is Nothing Then Set mCGridExSystem = Nothing
   If Not mCArraySystem Is Nothing Then Set mCArraySystem = Nothing
   If Not mCGridExSum Is Nothing Then Set mCGridExSum = Nothing
   If Not mCArraySum Is Nothing Then Set mCArraySum = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   Set frmEMSS451 = Nothing
    

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Repair_Code(ByVal sRepairCode As String, ByRef sRepairID As String, ByRef sRepairName As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Check_Repair_Code = False

If UBound(mArRepairType) <> -1 Then
   For i = 0 To UBound(mArRepairType)
      If Trim$(mArRepairType(i).REPAIR_TYPE_CODE) = sRepairCode Then
         sRepairID = mArRepairType(i).REPAIR_TYPE_ID
         sRepairName = mArRepairType(i).REPAIR_TYPE_NAME
         Check_Repair_Code = True
         GoTo BEFORE_EXIT
      End If
   Next
   Call GetResMsg(0, GetMsg(No_Data_Found, "ประเภทการซ่อม"), , vbInformation, MSG_TITLE_INFORMATION)
Else
   Call GetResMsg(0, GetMsg(No_Data_Found, "ประเภทการซ่อม"), "UBOUND(mArRepairType) =" & UBound(mArRepairType), vbInformation, MSG_TITLE_INFORMATION)
End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Repair_Code")
   err.Raise gErrhandler.LastErrNo, "Check_Repair_Code", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Repair_Code() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sServiceName As String, sCaption As String
LoadData_Repair_Code = False
sServiceName = "E4_LstRepairType"
sCaption = "ไม่สมารถแสดงข้อมูลการซ่อมได้"
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT

If Not CallService(gSASc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, sCaption, sServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_DATA_NOT_FOUND Then
      '..............
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sCaption, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RECORD_COUNT")
RowCount = Val(sData)

ReDim pData(3) As String

ReDim mArRepairType(0) As Repair_Type

For i = 0 To RowCount - 1

   pData(3) = gSASc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
   If Trim$(pData(3)) = FLAG_Y Then
      If i <> 0 Then     'ไม่ใช่ Record แรก
         ReDim Preserve mArRepairType(UBound(mArRepairType) + 1) As Repair_Type
      End If
      pData(0) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_ID" & "[" & i & "]")
      pData(1) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_CODE" & "[" & i & "]")
      pData(2) = gSASc.SASDGetValue(rcode, "REPAIR_TYPE_NAME" & "[" & i & "]")
      mArRepairType(UBound(mArRepairType)).REPAIR_TYPE_ID = pData(0)
      mArRepairType(UBound(mArRepairType)).REPAIR_TYPE_CODE = pData(1)
      mArRepairType(UBound(mArRepairType)).REPAIR_TYPE_NAME = pData(2)
   End If
Next

LoadData_Repair_Code = True



BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Repair_Code")
   err.Raise gErrhandler.LastErrNo, "LoadData_Repair_Code", gErrhandler.LastErrMsg
End Function

Private Sub grdSummary_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


      grdSummary.value(ColIndex) = Replace(grdSummary.value(ColIndex), ",", "")
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_BeforeColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSystem_BeforeColUpdate(ByVal row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sRepairCode As String, sRepairID As String, sRepairName As String
   Dim colCurrent  As JSColumn
    
   If ColIndex = CONST_REPAIR_GRD_SYS + 1 Then
   
      If Trim$(grdSystem.value(ColIndex)) <> "" Then
         sRepairCode = Trim$(grdSystem.value(ColIndex))
         If Not Check_Repair_Code(sRepairCode, sRepairID, sRepairName) Then
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSystem.Columns.ItemByPosition(ColIndex)
               grdSystem.SelStart = 0
               grdSystem.SelLength = Len(OldValue)
         Else
            grdSystem.value(CONST_HIDE_REPAIR_ID_SYS + 1) = sRepairID
            mCArraySystem.data(grdSystem.RowIndex(grdSystem.row), CONST_HIDE_REPAIR_ID_SYS) = sRepairID
         End If
      Else
            grdSystem.value(CONST_HIDE_REPAIR_ID_SYS + 1) = ""
            mCArraySystem.data(grdSystem.RowIndex(grdSystem.row), CONST_HIDE_REPAIR_ID_SYS) = ""
      End If
      
   ElseIf ColIndex = CONST_INDEX_GRD_SYS + 1 Then
   
      If Trim$(grdSystem.value(ColIndex)) <> "" Then
         If Not CheckNumberFloating(grdSystem.value(ColIndex), "9") Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ดัชนี", " [ตัวเลขจำนวนเต็ม 1 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSystem.Columns.ItemByPosition(ColIndex)
               grdSystem.SelStart = 0
               grdSystem.SelLength = Len(OldValue)
            txtIndex(0).Text = ""
            GoTo BEFORE_EXIT
         End If
      End If
      
      txtIndex(0).Text = ""
      
   End If



BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_BeforeColUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSummary_BeforeColUpdate(ByVal row As Long, ByVal ColIndex As Integer, ByVal OldValue As String, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRepairCode As String, sRepairID As String, sRepairName As String
   Dim colCurrent  As JSColumn
    
   If ColIndex = CONST_REPAIR_CODE_GRD_SUM + 1 Then
   
      If Trim$(grdSummary.value(ColIndex)) <> "" Then
         sRepairCode = Trim$(grdSummary.value(ColIndex))
         If Not Check_Repair_Code(sRepairCode, sRepairID, sRepairName) Then
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSummary.Columns.ItemByPosition(ColIndex)
               grdSummary.SelStart = 0
               grdSummary.SelLength = Len(OldValue)
         Else
            grdSummary.value(CONST_HIDE_REPAIR_ID_SUM + 1) = sRepairID
            mCArraySum.data(grdSummary.RowIndex(grdSummary.row), CONST_HIDE_REPAIR_ID_SUM) = sRepairID
         End If
      Else
         grdSummary.value(CONST_HIDE_REPAIR_ID_SUM + 1) = ""
         mCArraySum.data(grdSummary.RowIndex(grdSummary.row), CONST_HIDE_REPAIR_ID_SUM) = ""
      End If
      
   ElseIf ColIndex = CONST_SUM_REPAIR_GRD_SUM + 1 Then
      
      If Trim$(grdSummary.value(ColIndex)) <> "" Then
         If Not CheckNumberFloating(grdSummary.value(ColIndex), gConstFormat_16Digit) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ประเมินค่าซ่อม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            Cancel = True
            mLock.UnlockUI
            Set colCurrent = grdSummary.Columns.ItemByPosition(ColIndex)
               grdSummary.SelStart = 0
               grdSummary.SelLength = Len(OldValue)
            GoTo BEFORE_EXIT
         End If
      End If
       mCArraySum.data(grdSummary.RowIndex(grdSummary.row), CONST_SUM_REPAIR_GRD_SUM) = Format_Number(grdSummary.value(ColIndex), 2, False)
       Call ShowSummary
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_BeforeColUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowSummary()
On Error GoTo ErrHandle
Dim i As Long
Dim dblsum As Double

For i = 1 To mCArraySum.ItemCount
   dblsum = dblsum + Val(Format_Number(mCArraySum.data(i, CONST_SUM_REPAIR_GRD_SUM), 2, False))
Next

txtIndex(1).Text = Format_Number(dblsum, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowSummary")
   err.Raise gErrhandler.LastErrNo, "ShowSummary", gErrhandler.LastErrMsg
End Sub

Private Sub grdSummary_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If mScreenMode.Mode = Initial Then
   
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown Then
               KeyCode = 0
         End If
         
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSummary_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle


If mScreenMode.Mode = Initial Then
   If KeyAscii <> vbKeyReturn Then
         KeyAscii = 0
   End If
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSummary_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSystem_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If mScreenMode.Mode = Initial Then
   
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown Then
               KeyCode = 0
         End If
   Else
   
      If Trim$(mCArraySystem.data(grdSystem.RowIndex(grdSystem.row), CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> 2 Then
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown And KeyCode <> vbKeyDelete And KeyCode <> vbKeyBack Then
               KeyCode = 0
         End If
      Else
         If KeyCode <> vbKeyReturn And KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And _
            KeyCode <> vbKeyUp And KeyCode <> vbKeyDown And KeyCode <> vbKeyDelete And KeyCode <> vbKeyBack Then
               KeyCode = 0
         End If
      End If
      
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdSystem_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle


If mScreenMode.Mode = Initial Then
   If KeyAscii <> vbKeyReturn Then
         KeyAscii = 0
   End If
Else
   If Trim$(mCArraySystem.data(grdSystem.RowIndex(grdSystem.row), CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> 2 Then
      If KeyAscii <> vbKeyReturn Then
            KeyAscii = 0
      End If
   Else
      If grdSystem.COL = CONST_INDEX_GRD_SYS + 1 Then
         If (KeyAscii < Asc("0") Or KeyAscii > Asc("5")) And KeyAscii <> vbKeyBack Then
            KeyAscii = 0
         End If
      End If
   End If
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdSystem_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo ErrHandle


If Val(Trim$(mCArraySystem.data(RowBuffer.RowIndex, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS))) = 1 Then
   RowBuffer.RowStyle = "system"
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdSystem_RowFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "ที่อยู่") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(mskDate(index))


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   
   If index <> 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , , False) Then
      txtYear.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtYear.Text = GetBudgetYear(mskDate(0).Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CalBudget_Year(MskEd As MaskEdBox)
On Error GoTo ErrHandle
Dim lYear As Long, lMonth As Long, lDay As Long
Dim pData As String

If Trim$(MskEd.Text) = gConstMskDate Then
   txtYear.Text = ""
   GoTo BEFORE_EXIT
End If
pData = Trim$(MskEd.Text)
If InStr(pData, "_") <> 0 Then
   txtYear.Text = ""
   GoTo BEFORE_EXIT
End If

lYear = Val(Right$(pData, 4))
lMonth = Val(mID(pData, 4, 2))
lDay = Val(Left$(pData, 2))

If Val(lDay) > 31 Or Val(lMonth) > 12 Or Val(lYear) < Val(gConstYearLimit) Then
   txtYear.Text = ""
   GoTo BEFORE_EXIT
End If

pData = Format$(lDay, "00") & "/" & Format$(lMonth, "00") & "/" & Format$(lYear - 543, "0000")

If Not Validate_Date(pData, True, , , False) Then
   txtYear.Text = ""
   GoTo BEFORE_EXIT
End If

txtYear.Text = GetBudgetYear(MskEd.Text)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalBudget_Year")
   err.Raise gErrhandler.LastErrNo, "CalBudget_Year", gErrhandler.LastErrMsg
End Sub

Private Sub mskDateCheck_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDateCheck)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateCheck_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_Change()
On Error GoTo ErrHandle

txtTypeMachine.Text = "": txtBrand.Text = ""
txtMotor.Text = "": txtCasscic.Text = ""
txtIndex(0).Text = "": txtIndex(1).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskMachine)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 Dim sFormat As String
 Dim errcode As Long
 If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
    sFormat = gConstMachineFormat9
 Else 'นอกเงินทุน
    sFormat = gConstMachineFormat8
 End If
   
   
If KeyCode = vbKeyReturn Then
   Me.MousePointer = 11
   Screen.MousePointer = 11
   txtIndex(0).Text = "": txtIndex(1).Text = ""
   If MskMachine.Text <> sFormat Then
      If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
         GoTo BEFORE_EXIT
      Else
         If Not GetMachine_No Then GoTo BEFORE_EXIT
         If Not LoadDataSystem(errcode) Then
            mScreenMode.Mode = Initial
            Call bSetUI(mScreenMode.Mode)
            GoTo BEFORE_EXIT
         End If
      End If
   End If
End If

BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskRepairAt_Change()
On Error GoTo ErrHandle

   MskRepairAt.tag = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskRepairAt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskRepairAt_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If KeyCode = vbKeyReturn Then
   If MskRepairAt.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskRepairAt, "ควรซ่อมที่") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskRepairAt_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetail_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If index = 0 Then
      fra1.Visible = True
      fra3.Visible = False
   ElseIf index = 1 Then
      fra1.Visible = False
      fra3.Visible = True
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
         cmdExit.Enabled = True
         cmdAdd.Visible = True
         cmdSearch.Visible = True
         cmdExit.Visible = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         CmdProcess.Visible = False
         lblUnitMeter.Caption = ""
         mCheckLockMeter = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDocNo.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is Shape Then
               UI.tag = ""
            ElseIf TypeOf UI Is Image Then
               UI.tag = ""
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = False
               UI.tag = ""
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = False
            ElseIf TypeOf UI Is ComboBox Then
               If UI.ListCount = 3 Then
                  UI.listindex = 2
               End If
               UI.Enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = False
               If UI.name = MskMachine.name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
               ElseIf UI.name = MskAddress.name Or UI.name = MskRepairAt.name Then
                  UI.tag = ""
                  UI.Text = gConstOrgAddressFormat
               Else  ' Date
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdExit.name Or UI.name = cmdSearch.name Or UI.name = cmdPrint.name Then
                  UI.Enabled = cBoolTag(UI.tag)
               ElseIf UI.name = "cmdFind" Then
                  If UI.index = 0 Then
                     UI.Enabled = cBoolTag(UI.tag)
                  Else
                     UI.Enabled = False
                  End If
               Else
                  UI.Enabled = False
               End If
             ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = False
               UI.Text = ""
            End If
         Next
                  
      Case Enum_ScrMode.Add
      
         cmdAdd.Enabled = False
         cmdSearch.Enabled = False
         cmdPrint.Enabled = False
         cmdExit.Enabled = False
         cmdAdd.Visible = True
         cmdSearch.Visible = False
         cmdExit.Visible = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         CmdProcess.Visible = False
         lblUnitMeter.Caption = ""
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtDocNo.name Or UI.name = txtMile.name Or _
                  UI.name = txtRemark.name Or UI.name = cboEvaluateName.name Then
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is Shape Then
               UI.tag = ""
            ElseIf TypeOf UI Is Image Then
               UI.tag = ""
               UI.Picture = VB.LoadPicture()
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = True
               UI.tag = ""
            ElseIf TypeOf UI Is CheckBox Then
               UI.value = False
               UI.Enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.Enabled = True
               If UI.ListCount = 3 Then
                  UI.listindex = 2
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               
               If UI.name = MskMachine.name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
                  UI.Enabled = True
               ElseIf UI.name = MskAddress.name Or UI.name = MskRepairAt.name Then
                  UI.tag = ""
                  UI.Text = gConstOrgAddressFormat
                  UI.Enabled = True
               Else  ' Date
                  UI.Enabled = True
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or _
                  UI.name = cmdState.name Then
                  UI.Enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.index = 1 Or UI.index = 2 Or UI.index = 3 Then
                     UI.Enabled = cBoolTag(UI.tag)
                  Else
                     UI.Enabled = False
                  End If
               ElseIf UI.name = cmdDateCheck.name Then
                  UI.Enabled = True
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
               UI.Text = ""
            End If
         Next
         
      Case Enum_ScrMode.Edit
      
         cmdEdit.Enabled = False
         cmdAdd.Enabled = False
         cmdSearch.Enabled = False
         cmdPrint.Enabled = False
         cmdExit.Enabled = False
         cmdEdit.Visible = True
         cmdAdd.Visible = False
         cmdSearch.Visible = False
         cmdExit.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         CmdProcess.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtDocNo.name Or UI.name = txtMile.name Or _
                  UI.name = cboDriverName.name Or UI.name = txtRemark.name Or UI.name = cboEvaluateName.name Then
                  
                  UI.Locked = False
                  UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is Shape Then
              ' UI.Tag = ""
            ElseIf TypeOf UI Is Image Then
              ' UI.Tag = ""
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = True
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.Enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               
               If UI.name = MskMachine.name Then
'                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
'                     'UI.Text = gConstMachineFormat9
'                  Else ' นอกเงินทุน
'                     'UI.Text = gConstMachineFormat8
'                  End If
                  UI.Enabled = False
               Else  ' Date
                  UI.Enabled = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or _
                  UI.name = cmdState.name Then
                  UI.Enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.index = 0 Or UI.index = 2 Or UI.index = 3 Then
                     UI.Enabled = cBoolTag(UI.tag)
                  ElseIf UI.index = 1 Then
                     UI.Enabled = False
                  Else
                     UI.Enabled = cBoolTag(UI.tag)
                  End If
               ElseIf UI.name = cmdDateCheck.name Then
                  UI.Enabled = True
               Else
                  UI.Enabled = False
               End If
             ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
               
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(MskAddress)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle


If mScreenMode.Mode = Initial Then
   mScreenMode.Mode = Initial
   Call bSetUI(Initial)
   If mCArraySystem.ItemCount > 0 Then
      Call mCArraySystem.Clear
      Call mCGridExSystem.Rebind
   End If
   If mCArraySum.ItemCount > 0 Then
      Call mCArraySum.Clear
      Call mCGridExSum.Rebind
   End If
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtDocNo)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sCode As String
Dim errcode As Long

If KeyCode = vbKeyReturn Then

   If Not CheckKeyDown_Permission(cmdFind(0).tag, KeyCode) Then
      GoTo BEFORE_EXIT
   End If

   If mScreenMode.Mode = Initial Then
      If Trim$(txtDocNo.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         Call bSetUI(mScreenMode.Mode)
         sCode = Trim$(txtDocNo.Text)
         If Not LoadData(errcode, "E", sCode) Then GoTo BEFORE_EXIT
            Call Enable_Master(errcode)
            mLock.UnlockUI
            If txtDocNo.Enabled Then txtDocNo.SetFocus
      End If
   Else
      'SendKeys "{TAB}"
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMile_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtMile)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMile_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskRepairAt_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(MskRepairAt)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskRepairAt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_DocNo1() As Boolean
On Error GoTo ErrHandle

Validate_DocNo1 = False

'If Trim$(txtDocNo1.Text) = "" Then
'   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "อ้างถึงเลขที่บันทึก จน.1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   If cmdFind(1).Enabled Then cmdFind(1).SetFocus
'   GoTo BEFORE_EXIT
'End If

If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
   GoTo BEFORE_EXIT
End If

Validate_DocNo1 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo1")
   err.Raise gErrhandler.LastErrNo, "Validate_DocNo1", gErrhandler.LastErrMsg
End Function

Private Sub Calculate_Index()
On Error GoTo ErrHandle
Dim mCArrayWeight As CGrdArray
Dim mCArrayIndicator As CGrdArray
Dim mCArrayCalSum As CGrdArray
Dim errcode As Long
Dim sCode As String

Set mCArrayWeight = New CGrdArray
Call mCArrayWeight.init(CONST_COUNT_WEIGHT)

Set mCArrayIndicator = New CGrdArray
Call mCArrayIndicator.init(CONST_COUNT_INDICATOR)

Set mCArrayCalSum = New CGrdArray
Call mCArrayCalSum.init(CONST_COUNT_SUM_GRD_SUM)

If Not Validate_DocNo1 Then GoTo BEFORE_EXIT
sCode = Left$(MskMachine.Text, 2)
If Not LoadWeight(errcode, mCArrayWeight, sCode) Then GoTo BEFORE_EXIT ' Load  'weight
If Not LoadEquip_Indicator(errcode, mCArrayIndicator) Then GoTo BEFORE_EXIT  ' Load  ดัชนี

If Not Check_Weigth(mCArrayWeight) Then GoTo BEFORE_EXIT  ' check  Weight
Call Cal_SystemDetail(mCArrayIndicator, mCArrayCalSum)  ' คำนวณระบบ ย่อย
Call ShowSystemToGridSummary(mCArrayCalSum)
Call Cal_SystemMain(mCArrayIndicator, mCArrayWeight, mCArrayCalSum)  ' แสดง ดัชนีสภาพรวม

BEFORE_EXIT:
   If Not mCArrayWeight Is Nothing Then Set mCArrayWeight = Nothing
   If Not mCArrayIndicator Is Nothing Then Set mCArrayIndicator = Nothing
   If Not mCArrayCalSum Is Nothing Then Set mCArrayCalSum = Nothing
   Exit Sub
ErrHandle:
   If Not mCArrayWeight Is Nothing Then Set mCArrayWeight = Nothing
   If Not mCArrayIndicator Is Nothing Then Set mCArrayIndicator = Nothing
   If Not mCArrayCalSum Is Nothing Then Set mCArrayCalSum = Nothing
   
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Index")
   err.Raise gErrhandler.LastErrNo, "Calculate_Index", gErrhandler.LastErrMsg
End Sub

Private Sub ShowSystemToGridSummary(ByVal mCArrayCalSum As CGrdArray)
On Error GoTo ErrHandle
Dim i As Long
Dim lngResult As Long
Dim pDataSum() As String
ReDim pDataSum(CONST_COUNT_SUM_GRD_SUM - 1) As String

'############### เฉพาะ ที่ กรอรก เพื่อคำนวณดัชนี ######################
For i = 1 To mCArrayCalSum.ItemCount
   lngResult = mCArraySum.FindItem(CONST_SYSTEM_CODE_GRD_SUM, Trim$(mCArrayCalSum.data(i, CONST_SYSTEM_CODE_GRD_SUM)))
   If lngResult <> 0 Then  ' มีอยู่แล้ว
      mCArraySum.data(lngResult, CONST_INDEX_GRD_SUM) = mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)
   Else  ' ยังไม่มี
      pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = mCArrayCalSum.data(i, CONST_SYSTEM_CODE_GRD_SUM)
      pDataSum(CONST_DETAIL_GRD_SUM) = mCArrayCalSum.data(i, CONST_DETAIL_GRD_SUM)
      pDataSum(CONST_INDEX_GRD_SUM) = mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)
      pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
      pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
      pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
      pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = mCArrayCalSum.data(i, CONST_HIDE_SYSTEM_ID_GRD_SUM)
      mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
   End If
Next


For i = 1 To mCArraySum.ItemCount
   lngResult = mCArrayCalSum.FindItem(CONST_SYSTEM_CODE_GRD_SUM, Trim$(mCArraySum.data(i, CONST_SYSTEM_CODE_GRD_SUM)))
   If lngResult = 0 Then
      mCArraySum.data(i, CONST_INDEX_GRD_SUM) = ""
   End If
Next

mCGridExSum.Rebind
Call CheckScroll_GrdSum

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowSystemToGridSummary")
   err.Raise gErrhandler.LastErrNo, "ShowSystemToGridSummary", gErrhandler.LastErrMsg
End Sub


Private Sub Cal_SystemMain(ByVal mCArrayIndicator As CGrdArray, ByVal mCArrayWeight As CGrdArray, ByVal mCArrayCalSum As CGrdArray)
On Error GoTo ErrHandle
Dim i, k As Long
Dim dblIndicatorAvg As Double
Dim dblIndicatorByMainSys As Double
Dim dblIndicatorSumMainSys As Double
Dim dblEquipIndicator As Double
Dim dblSummary As Double
Dim lngResult As Long
Dim blnFlagNotCal As Boolean '  ไว้ check ว่า  แต่ละระบบ มีการคำนวณมาหรือเปล่า ถ้า ไม่มีการคำนวณเลย = TRUE
Dim dblSumWeight As Double

blnFlagNotCal = True

For i = 1 To mCArrayCalSum.ItemCount
   If Trim$(mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)) <> "" Then
      lngResult = mCArrayWeight.FindItem(CONST_SYSTEM_ID_WEI, Trim$(mCArrayCalSum.data(i, CONST_HIDE_SYSTEM_ID_GRD_SUM)))
      dblSumWeight = dblSumWeight + Val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI))
   End If
Next

For i = 1 To mCArrayCalSum.ItemCount
'######################  หา ค่าเฉลี่ยจาก ดัชนีสภาพ ######################
   lngResult = mCArrayIndicator.FindItem(CONST_EQ_IND_ID_INDICATOR, Trim$(mCArrayCalSum.data(i, CONST_INDEX_GRD_SUM)))
   If lngResult <> 0 Then
      dblIndicatorAvg = Val(mCArrayIndicator.data(lngResult, CONST_EFFICIENCY_AVG_INDICATOR))
      '######################  หา ค่าเฉลี่ยจาก weight ######################
         lngResult = mCArrayWeight.FindItem(CONST_SYSTEM_ID_WEI, Trim$(mCArrayCalSum.data(i, CONST_HIDE_SYSTEM_ID_GRD_SUM)))
         If lngResult <> 0 Then
            dblIndicatorByMainSys = 0
            If dblSumWeight <> 0 Then
               If Val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI)) <> 0 Then
                    dblIndicatorByMainSys = Val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI)) * dblIndicatorAvg / dblSumWeight
               End If
            End If
            dblIndicatorSumMainSys = dblIndicatorSumMainSys + Format_Number(dblIndicatorByMainSys, 2, False)
         End If
      blnFlagNotCal = False
      
   End If
Next

If Not blnFlagNotCal Then

   dblIndicatorSumMainSys = Format_Number(CStr(dblIndicatorSumMainSys), 2, False)
   For k = 1 To mCArrayIndicator.ItemCount
     If dblIndicatorSumMainSys >= Val(mCArrayIndicator.data(k, CONST_EFFICIENCY_FROM_INDICATOR)) Then
            txtIndex(0).Text = mCArrayIndicator.data(k, CONST_EQ_IND_ID_INDICATOR)
            Exit For
     End If
   Next
   
Else

   txtIndex(0).Text = ""
   
End If

For i = 1 To mCArraySum.ItemCount
   dblSummary = dblSummary + Val(Replace(mCArraySum.data(i, CONST_SUM_REPAIR_GRD_SUM), ",", ""))
Next
   txtIndex(1).Text = Format_Number(dblSummary, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_SystemMain")
   err.Raise gErrhandler.LastErrNo, "Cal_SystemMain", gErrhandler.LastErrMsg
End Sub

Private Sub Cal_SystemDetail(ByVal mCArrayIndicator As CGrdArray, mCArraySum As CGrdArray)
On Error GoTo ErrHandle
Dim dblEffAvg As Double
Dim dblCountSubSystem As Double
Dim sRefSystemID As String, sSystemCode As String, sSystemName As String
Dim lngRowSystem As Long
Dim pDataSum() As String
Dim lngResult As Long
Dim i, k As Long

ReDim pDataSum(CONST_COUNT_SUM_GRD_SUM - 1) As String

For i = 1 To mCArraySystem.ItemCount
   If Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> "1" Then  ' เฉพาะระบบย่อย
   
      If Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS)) <> "" Then  ' เอาเฉพาะที่ระบุ ดัชนี
         lngResult = mCArrayIndicator.FindItem(CONST_EQ_IND_ID_INDICATOR, Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS)))
         If lngResult <> 0 Then
            dblEffAvg = dblEffAvg + Val(mCArrayIndicator.data(lngResult, CONST_EFFICIENCY_AVG_INDICATOR))
         End If
         dblCountSubSystem = dblCountSubSystem + 1
      End If
      
   Else ' เฉพาะระบบใหญ่
   
         If i <> 1 Then   'ไม่ใช่ row แรก
            If dblCountSubSystem <> 0 Then    ' ใส่ข้อมูลมาคำนวณดัชนี
               dblEffAvg = dblEffAvg / dblCountSubSystem
               dblEffAvg = Format_Number(CStr(dblEffAvg), 2, False)
               For k = 1 To mCArrayIndicator.ItemCount
                 If dblEffAvg >= Val(mCArrayIndicator.data(k, CONST_EFFICIENCY_FROM_INDICATOR)) Then
                        pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
                        pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
                        pDataSum(CONST_INDEX_GRD_SUM) = mCArrayIndicator.data(k, CONST_EQ_IND_ID_INDICATOR)
                        pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
                        pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
                        pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
                        pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
                        mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
                        mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
                        Exit For
                 End If
               Next
               
            Else ' ไม่มีข้อมูลมาคำนวณดัชนี
               
               pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
               pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
               pDataSum(CONST_INDEX_GRD_SUM) = ""
               pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
               pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
               pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
               pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
               mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
               mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
               
            End If
            dblEffAvg = 0
            dblCountSubSystem = 0
         End If
         
         sRefSystemID = Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_ID_SYS))
         sSystemCode = Trim$(mCArraySystem.data(i, CONST_SYSTEM_GRD_SYS))
         sSystemName = Trim$(mCArraySystem.data(i, CONST_DETAIL_GRD_SYS))
         lngRowSystem = i
   End If
Next

'################# ADD ROW  สุดท้ายด้วย#####################
If dblCountSubSystem <> 0 Then   ' ใส่ข้อมูลมาคำนวณดัชนี
   dblEffAvg = dblEffAvg / dblCountSubSystem
   dblEffAvg = Format_Number(CStr(dblEffAvg), 2, False)
   For k = 1 To mCArrayIndicator.ItemCount
     If dblEffAvg >= Val(mCArrayIndicator.data(k, CONST_EFFICIENCY_FROM_INDICATOR)) Then
            pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
            pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
            pDataSum(CONST_INDEX_GRD_SUM) = mCArrayIndicator.data(k, CONST_EQ_IND_ID_INDICATOR)
            pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
            pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
            pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
            pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
            mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
            mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
            Exit For
     End If
   Next
Else ' ไม่มีข้อมูลมาคำนวณดัชนี
   
   pDataSum(CONST_SYSTEM_CODE_GRD_SUM) = sSystemCode
   pDataSum(CONST_DETAIL_GRD_SUM) = sSystemName
   pDataSum(CONST_INDEX_GRD_SUM) = ""
   pDataSum(CONST_REPAIR_CODE_GRD_SUM) = ""
   pDataSum(CONST_SUM_REPAIR_GRD_SUM) = ""
   pDataSum(CONST_HIDE_REPAIR_ID_SUM) = ""
   pDataSum(CONST_HIDE_SYSTEM_ID_GRD_SUM) = sRefSystemID
   mCArraySum.Add pDataSum  ' เก็บลง Array เพื่อจะนำไป show grid 2
   mCArraySystem.data(lngRowSystem, CONST_HIDE_INDEX_GRD_SYS) = pDataSum(CONST_INDEX_GRD_SUM) 'เก็บให้  grid ตัวแรกด้วยเพื่อไว้
   
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cal_SystemDetail")
   err.Raise gErrhandler.LastErrNo, "Cal_SystemDetail", gErrhandler.LastErrMsg
End Sub

Private Function Check_Weigth(mCArrayWeight As CGrdArray) As Boolean
On Error GoTo ErrHandle
Dim i, k As Long
Dim lngResult As Long
Dim sSystemCode As String

Check_Weigth = False

For i = 1 To mCArraySystem.ItemCount
    If Trim$(mCArraySystem.data(i, CONST_HIDE_SYSTEM_LEVEL_GRD_SYS)) <> "1" Then  ' เฉพาะระบบย่อย
       lngResult = mCArrayWeight.FindItem(CONST_SYSTEM_ID_WEI, Trim$(mCArraySystem.data(i, CONST_HIDE_REF_SYSTEM_ID_GRD_SYS)))
       If lngResult <> 0 Then
          If Val(mCArrayWeight.data(lngResult, CONST_WEIGHT_WEI)) = 0 And Trim$(mCArraySystem.data(i, CONST_INDEX_GRD_SYS)) <> "" Then   '  check wegiht  เท่ากับ 0 หรือเปล่า
             sSystemCode = mCArraySystem.data(i, CONST_SYSTEM_GRD_SYS)
             Call GetResMsg(0, "กรอกข้อมูลไม่ถูกต้องเนื่องจากบางระบบ " & sSystemCode & vbNewLine & "ที่ป้อน ไม่มีในข้อมูล Model Weight", , vbExclamation, MSG_TITLE_EXCLAMATION)
             If MsgBox("ต้องการคำนวณดัชนีสภาพหรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
                GoTo STEP_NEXT
          End If
       End If
    End If
Next

STEP_NEXT:
Check_Weigth = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Weigth")
   err.Raise gErrhandler.LastErrNo, "Check_Weigth", gErrhandler.LastErrMsg
End Function


Private Function LoadWeight(ByRef errcode As Long, mArray As CGrdArray, ByVal sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim mServiceName As String
Dim i As Long
LoadWeight = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT

mServiceName = "E8_LstModelWeightD"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_DATA_NOT_FOUND Then
   errcode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ", vbNewLine & "ไม่พบข้อมูล Weight"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
RowCount = Val(sData)
ReDim pData(CONST_COUNT_WEIGHT - 1) As String

For i = 0 To RowCount - 1
   
   pData(CONST_SYSTEM_ID_WEI) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
   pData(CONST_WEIGHT_WEI) = SASDGetValue_Array(gSASc, rcode, "WEIGHT", i)
   mArray.Add pData
   
Next


LoadWeight = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadWeight")
   err.Raise gErrhandler.LastErrNo, "LoadWeight", gErrhandler.LastErrMsg
End Function

Private Function LoadEquip_Indicator(ByRef errcode As Long, mArray As CGrdArray) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim mServiceName As String
Dim i As Long
LoadEquip_Indicator = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_LstEquipIndicator"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_DATA_NOT_FOUND Then
   errcode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ", vbNewLine & "ไม่พบข้อมูลดัชนีสภาพ"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Calculate_Data_Fail, "ดัชนีสภาพ"), mServiceName & " " & sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
RowCount = Val(sData)
ReDim pData(CONST_COUNT_INDICATOR - 1) As String

For i = 0 To RowCount - 1
   
   pData(CONST_EQ_IND_ID_INDICATOR) = SASDGetValue_Array(gSASc, rcode, "EQ_IND_ID", i)
   pData(CONST_EFFICIENCY_FROM_INDICATOR) = SASDGetValue_Array(gSASc, rcode, "EFFICIENCY_FROM", i)
   pData(CONST_EFFICIENCY_TO_INDICATOR) = SASDGetValue_Array(gSASc, rcode, "EFFICIENCY_TO", i)
   pData(CONST_EFFICIENCY_AVG_INDICATOR) = SASDGetValue_Array(gSASc, rcode, "EFFICIENCY_AVG", i)
   mArray.Add pData
   
Next


LoadEquip_Indicator = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadEquip_Indicator")
   err.Raise gErrhandler.LastErrNo, "LoadEquip_Indicator", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sSD7_ID As String
Dim sMsgThai As String
Dim sDataThai As String

Dim mServiceName As String
Delete_ToDB = False

sSD7_ID = Trim$(txtDocNo.tag)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SD7_ID", sSD7_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

mServiceName = "E4_DelEquipEvaluate"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If Val(sData) = RET_DUPLICATE_DATA Or Val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sMsgThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Confirm_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sSD7_ID As String
Dim sMsgThai As String
Dim sDataThai As String
Dim sMsg As String
Dim mServiceName As String
Confirm_ToDB = False

sMsg = "ไม่สามารถปรับปรุงดัชนีได้ เนื่องจาก"

sSD7_ID = Trim$(txtDocNo.tag)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SD7_ID", sSD7_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

mServiceName = "E4_UpdEquipIndicator"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If Val(sData) = RET_DUPLICATE_DATA Or Val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, sMsg & "เนื่องจาก" & vbNewLine & sMsgThai, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf Val(sData) = RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Confirm_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Confirm_ToDB")
   err.Raise gErrhandler.LastErrNo, "Confirm_ToDB", gErrhandler.LastErrMsg
End Function


Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub


Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If Val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf Val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSASc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSASc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
If mskAd.name = MskRepairAt.name Then
   If Trim$(pData(4)) <> "P" And Trim$(pData(4)) <> "R" Then
      Call GetResMsg(0, "หน่วยงานที่เลือกไม่สามารถซ่อมได้", , vbCritical, MSG_TITLE_CRITICAL)
   End If
End If

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub Change_EditType(ByVal enumEdit As enumTypeEditType)
On Error GoTo ErrHandle


   If enumEdit = EditNone Then
   
      grdSystem.Columns(CONST_INDEX_GRD_SYS + 1).EditType = jgexEditNone
      grdSystem.Columns(CONST_REPAIR_GRD_SYS + 1).EditType = jgexEditNone
      mCGridExSystem.Prompt_Clear
      
      grdSummary.Columns(CONST_REPAIR_CODE_GRD_SUM + 1).EditType = jgexEditNone
      grdSummary.Columns(CONST_SUM_REPAIR_GRD_SUM + 1).EditType = jgexEditNone
      mCGridExSum.Prompt_Clear
            
   ElseIf enumEdit = EditText Then
   
      grdSystem.Columns(CONST_INDEX_GRD_SYS + 1).EditType = jgexEditTextBox
      grdSystem.Columns(CONST_REPAIR_GRD_SYS + 1).EditType = jgexEditTextBox
      mCGridExSystem.Prompt_Clear
      Call mCGridExSystem.Prompt_Add(CONST_INDEX_GRD_SYS + 1)
      Call mCGridExSystem.Prompt_Add(CONST_REPAIR_GRD_SYS + 1)
            
      grdSummary.Columns(CONST_REPAIR_CODE_GRD_SUM + 1).EditType = jgexEditTextBox
      grdSummary.Columns(CONST_SUM_REPAIR_GRD_SUM + 1).EditType = jgexEditTextBox
      mCGridExSum.Prompt_Clear
      Call mCGridExSum.Prompt_Add(CONST_REPAIR_CODE_GRD_SUM + 1)
      Call mCGridExSum.Prompt_Add(CONST_SUM_REPAIR_GRD_SUM + 1)
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_EditType")
   err.Raise gErrhandler.LastErrNo, "Change_EditType", gErrhandler.LastErrMsg
End Sub
