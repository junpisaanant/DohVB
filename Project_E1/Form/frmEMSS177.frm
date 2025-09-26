VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS177 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7410
   ClientLeft      =   165
   ClientTop       =   1305
   ClientWidth     =   11955
   LinkTopic       =   "Form1"
   ScaleHeight     =   7410
   ScaleWidth      =   11955
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   150
      TabIndex        =   34
      Top             =   6660
      Width           =   11445
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   3960
         TabIndex        =   22
         Top             =   45
         Width           =   1305
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   19
         Top             =   45
         Width           =   1305
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1320
         TabIndex        =   20
         Top             =   45
         Width           =   1305
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2640
         TabIndex        =   21
         Top             =   45
         Width           =   1305
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8790
         TabIndex        =   25
         Top             =   45
         Visible         =   0   'False
         Width           =   1305
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10125
         TabIndex        =   27
         Top             =   45
         Width           =   1305
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10125
         TabIndex        =   26
         Top             =   45
         Width           =   1305
      End
      Begin VB.CommandButton cmdMachineOrgPre 
         Caption         =   "เครื่องจักรกลในสังกัด"
         Height          =   375
         Left            =   7230
         TabIndex        =   24
         Top             =   45
         Width           =   1725
      End
      Begin VB.CommandButton cmdConfirmPre 
         Caption         =   "เสนอส่วนกลาง"
         Height          =   375
         Left            =   5280
         TabIndex        =   23
         Top             =   45
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   120
      TabIndex        =   28
      Top             =   -30
      Width           =   11550
      Begin VB.CommandButton cmdTmpSearch 
         Caption         =   "..."
         Height          =   255
         Left            =   600
         TabIndex        =   68
         Top             =   210
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.CommandButton cmdTmpCancel 
         Caption         =   "..."
         Height          =   255
         Left            =   120
         TabIndex        =   67
         Top             =   180
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   29
         Top             =   6210
         Width           =   11310
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3600
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   0
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   0
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtUpdateDatetime 
            Height          =   315
            Left            =   9360
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   0
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   750
            TabIndex        =   38
            TabStop         =   0   'False
            Top             =   0
            Width           =   1755
            _ExtentX        =   3096
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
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
         Begin VB.Label lblCreateDatetime 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2430
            TabIndex        =   33
            Top             =   45
            Width           =   1140
         End
         Begin VB.Label lblCreateUser 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -330
            TabIndex        =   32
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label lblUpdateUser 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5295
            TabIndex        =   31
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label lblUpdateDatetime 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7950
            TabIndex        =   30
            Top             =   45
            Width           =   1365
         End
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   5115
         TabIndex        =   0
         Top             =   240
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.Frame fraMain 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   0  'None
         Height          =   5235
         Left            =   60
         TabIndex        =   41
         Top             =   900
         Width           =   11415
         Begin VB.Frame fra1 
            BackColor       =   &H00C0C0FF&
            Height          =   5085
            Left            =   30
            TabIndex        =   42
            Top             =   90
            Width           =   11295
            Begin VB.Frame Frame2 
               BackColor       =   &H00FFFFFF&
               Height          =   2115
               Left            =   60
               TabIndex        =   43
               Top             =   3030
               Width           =   11265
               Begin VB.ComboBox cboReqPriority 
                  Height          =   315
                  Left            =   1560
                  TabIndex        =   4
                  Top             =   240
                  Width           =   3300
               End
               Begin VB.CommandButton cmdAddDetail 
                  Caption         =   "เพิ่มรายการ"
                  Height          =   345
                  Left            =   9720
                  TabIndex        =   1
                  Top             =   240
                  Width           =   1365
               End
               Begin VB.CommandButton cmdDohNo 
                  Caption         =   "..."
                  Height          =   345
                  Left            =   8550
                  Style           =   1  'Graphical
                  TabIndex        =   9
                  Top             =   210
                  Width           =   375
               End
               Begin VB.CommandButton cmdEqType 
                  Caption         =   "..."
                  Height          =   345
                  Left            =   2020
                  TabIndex        =   6
                  TabStop         =   0   'False
                  Top             =   555
                  Width           =   375
               End
               Begin VB.CommandButton cmdRentGroup 
                  Caption         =   "..."
                  Height          =   345
                  Left            =   2020
                  TabIndex        =   8
                  TabStop         =   0   'False
                  Top             =   915
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtRentGroupCode 
                  Height          =   315
                  Left            =   1560
                  TabIndex        =   7
                  Top             =   930
                  Width           =   420
                  _ExtentX        =   741
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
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
               Begin EMS.SmartTextBox txtDescription 
                  Height          =   315
                  Left            =   6750
                  TabIndex        =   11
                  Top             =   930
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
               Begin EMS.SmartTextBox txtReqRemark 
                  Height          =   315
                  Left            =   6750
                  TabIndex        =   12
                  Top             =   1305
                  Width           =   2775
                  _ExtentX        =   4895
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
               Begin EMS.SmartTextBox txtEqTypeCode 
                  Height          =   315
                  Left            =   1560
                  TabIndex        =   5
                  Top             =   570
                  Width           =   420
                  _ExtentX        =   741
                  _ExtentY        =   556
                  Alignment       =   2
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   1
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
               Begin EMS.SmartTextBox txtEqTypeName 
                  Height          =   315
                  Left            =   2475
                  TabIndex        =   44
                  TabStop         =   0   'False
                  Top             =   570
                  Width           =   2355
                  _ExtentX        =   4154
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtReqQuantity 
                  Height          =   315
                  Left            =   1560
                  TabIndex        =   45
                  TabStop         =   0   'False
                  Top             =   1305
                  Width           =   855
                  _ExtentX        =   1508
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  InputStyle      =   1
                  MaxValue        =   0
                  MaxLength       =   9
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox txtRentPerYear 
                  Height          =   315
                  Left            =   6750
                  TabIndex        =   13
                  Top             =   1680
                  Width           =   735
                  _ExtentX        =   1296
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   1
                  MaxValue        =   0
                  MaxLength       =   9
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox txtRentGroupName 
                  Height          =   315
                  Left            =   2475
                  TabIndex        =   46
                  TabStop         =   0   'False
                  Top             =   930
                  Width           =   2355
                  _ExtentX        =   4154
                  _ExtentY        =   556
                  BackColor       =   14737632
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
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
               Begin EMS.SmartTextBox txtAddQuantity 
                  Height          =   315
                  Left            =   6750
                  TabIndex        =   10
                  Top             =   570
                  Width           =   855
                  _ExtentX        =   1508
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   1
                  MaxValue        =   0
                  MaxLength       =   9
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox txtStrunt 
                  Height          =   315
                  Left            =   6750
                  TabIndex        =   47
                  TabStop         =   0   'False
                  Top             =   210
                  Width           =   855
                  _ExtentX        =   1508
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  InputStyle      =   1
                  MaxValue        =   0
                  MaxLength       =   9
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin VB.CommandButton cmdDeleteDetail 
                  Caption         =   "ลบรายการ"
                  Height          =   345
                  Left            =   9720
                  TabIndex        =   3
                  Top             =   1080
                  Width           =   1365
               End
               Begin VB.CommandButton cmdSaveDetail 
                  Caption         =   "บันทึกรายการ"
                  Height          =   345
                  Left            =   9720
                  TabIndex        =   14
                  Top             =   660
                  Width           =   1365
               End
               Begin VB.CommandButton cmdCancelDetail 
                  Caption         =   "ยกเลิกรายการ"
                  Height          =   345
                  Left            =   9720
                  TabIndex        =   15
                  Top             =   1080
                  Width           =   1365
               End
               Begin VB.CommandButton cmdEditDetail 
                  Caption         =   "แก้ไขรายการ"
                  Height          =   345
                  Left            =   9720
                  TabIndex        =   2
                  Top             =   660
                  Width           =   1365
               End
               Begin VB.Label lblReqQuantity 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "จำนวนที่ต้องการ "
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   360
                  TabIndex        =   60
                  Top             =   1365
                  Width           =   1185
               End
               Begin VB.Label lblDescription 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "รายละเอียดเครื่องจักรกล"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   4980
                  TabIndex        =   59
                  Top             =   990
                  Width           =   1725
               End
               Begin VB.Label lblRentPerYear 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ประมาณการเช่า ต่อปี "
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   5235
                  TabIndex        =   58
                  Top             =   1740
                  Width           =   1500
               End
               Begin VB.Label lblReqRemark 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "เหตุผลที่ต้องการ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   5580
                  TabIndex        =   57
                  Top             =   1365
                  Width           =   1125
               End
               Begin VB.Label lblRentGroup 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "กลุ่มเครื่องจักรกล "
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   285
                  TabIndex        =   56
                  Top             =   990
                  Width           =   1260
               End
               Begin VB.Label lblEqType 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "รหัสเครื่องจักรกล  "
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   255
                  TabIndex        =   55
                  Top             =   630
                  Width           =   1290
               End
               Begin VB.Label Label13 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชั่วโมง ต่อ คัน/เครื่อง"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   7560
                  TabIndex        =   54
                  Top             =   1740
                  Width           =   1470
               End
               Begin VB.Label Label14 
                  BackStyle       =   0  'Transparent
                  Caption         =   "คัน/เครื่อง"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   2490
                  TabIndex        =   53
                  Top             =   1320
                  Width           =   1245
               End
               Begin VB.Label Label15 
                  BackStyle       =   0  'Transparent
                  Caption         =   "คัน/เครื่อง"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   7680
                  TabIndex        =   52
                  Top             =   585
                  Width           =   1245
               End
               Begin VB.Label Label16 
                  BackStyle       =   0  'Transparent
                  Caption         =   "คัน/เครื่อง"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   7680
                  TabIndex        =   51
                  Top             =   270
                  Width           =   1245
               End
               Begin VB.Label lblReqPriority 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "ลำดับความสำคัญ"
                  ForeColor       =   &H00FF0000&
                  Height          =   255
                  Left            =   360
                  TabIndex        =   50
                  Top             =   240
                  Width           =   1215
               End
               Begin VB.Label lblStrunt 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "จำนวนที่ทดแทน"
                  ForeColor       =   &H00000000&
                  Height          =   255
                  Left            =   5520
                  TabIndex        =   49
                  Top             =   240
                  Width           =   1215
               End
               Begin VB.Label lblAddQuantity 
                  BackColor       =   &H00FFFFFF&
                  Caption         =   "จำนวนที่เพิ่มเติม"
                  Height          =   255
                  Left            =   5520
                  TabIndex        =   48
                  Top             =   600
                  Width           =   1215
               End
            End
            Begin GridEX20.GridEX grdEX 
               Height          =   2820
               Left            =   60
               TabIndex        =   61
               Top             =   150
               Width           =   11265
               _ExtentX        =   19870
               _ExtentY        =   4974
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
               FormatStyle(1)  =   "frmEMSS177.frx":0000
               FormatStyle(2)  =   "frmEMSS177.frx":015C
               FormatStyle(3)  =   "frmEMSS177.frx":020C
               FormatStyle(4)  =   "frmEMSS177.frx":02C0
               FormatStyle(5)  =   "frmEMSS177.frx":0398
               FormatStyle(6)  =   "frmEMSS177.frx":0450
               FormatStyle(7)  =   "frmEMSS177.frx":0530
               ImageCount      =   0
               PrinterProperties=   "frmEMSS177.frx":0550
            End
         End
         Begin VB.Frame fraSignName 
            BackColor       =   &H00FFFFFF&
            Height          =   4935
            Left            =   540
            TabIndex        =   62
            Top             =   60
            Width           =   10545
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Left            =   1785
               Style           =   1  'Graphical
               TabIndex        =   18
               TabStop         =   0   'False
               Top             =   660
               Width           =   375
            End
            Begin EMS.ComboSelect cboSignName 
               Height          =   315
               Left            =   750
               TabIndex        =   16
               Top             =   270
               Width           =   2865
               _ExtentX        =   5054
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
               RoleName        =   "เจ้าหน้าที่พัสดุ"
            End
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Left            =   750
               TabIndex        =   17
               Top             =   660
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               AllowPrompt     =   -1  'True
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.Label Label38 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               Caption         =   "ลงวันที่"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   240
               TabIndex        =   66
               Top             =   660
               Width           =   480
            End
            Begin VB.Label Label55 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               BackStyle       =   0  'Transparent
               Caption         =   "ลงชื่อ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   375
               TabIndex        =   65
               Top             =   300
               Width           =   360
            End
            Begin VB.Label Label56 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "(PS/FDR)"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3630
               TabIndex        =   64
               Top             =   330
               Width           =   705
            End
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   330
         Left            =   60
         TabIndex        =   63
         Top             =   570
         Width           =   3390
         _ExtentX        =   5980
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
      Begin VB.Label lbStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สามารถบันทึกข้อมูล ตั้งแต่วันที่ 1 ต.ค. 2553 - 31 ต.ค. 2553"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Left            =   5430
         TabIndex        =   40
         Top             =   285
         Width           =   5625
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H000000FF&
         Height          =   330
         Left            =   3540
         TabIndex        =   39
         Top             =   285
         Width           =   1485
      End
   End
End
Attribute VB_Name = "frmEMSS177"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'frame.width = 11550
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS177"
Private Const SCREEN_ID = "EMSS177"
Private Const TITLE_NAME = "บันทึกข้อมูลความต้องการประจำปี"

Private mClsReport As clsReport
Private mErrCode As Long

Private mIn_Out As String
Private mColDohID As Collection

Private mArray As CgrdArray
Private mArrayDataDohID As CgrdArray
Private mGridEX As CGridEX

Private sRentGroupNameTemp As String
Private sEqTypeNameTemp As String

Private bFlagSaveDtlClick As Boolean

Private iMode As Enum_ScrMode
Private iModeDetail As Enum_ScrMode

Private mCheckCancal As Boolean
Private mFlagCheckKeyEnter As Boolean

Private mOBJECT_CODE As String
Private mHaveDataBudgetYear As Boolean ' ใช้ Check ว่า มีปีงบประมาณแล้วหรือยัง?

Private mEqReqID As String
Private mBudgetYear As String
Private mReqPriorityNo As String
Private mOrgId As String
Private mEqReqStatus As String
Private mEQTypeCode As String
Private mEQTypeName As String
Private mRentGroupCode As String
Private mRentGroupName As String
Private mReqStrunt As String

Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String


Private mReqPriority() As String
Private mCountReqPriority As Long
Private mIndexCombo As Long
Private mTMpCollection As Collection
Private mFlagClickCmdDohNoFirst As Boolean

'############################## Detail #############################
Private Const CONST_REQ_PRIORITY_DESC = 0 '[n]  ความสำคัญ
Private Const CONST_TYPE_RENT_GROUP_CODE = 1 '[n]  รหัส-กลุ่ม เครื่องจักรกล
Private Const CONST_REQ_DETAIL = 2 '[n]  รายละเอียดเครื่องจักร
Private Const CONST_REQ_QUANTITY = 3 '[n]  จำนวนที่ต้องการ
Private Const CONST_ADD_QUANTITY = 4 '[n]  จำนวนที่เพิ่มเติม
Private Const CONST_REQ_STRUNT = 5 '[n]  จำนวนที่ทดแทน
Private Const CONST_REQ_REMARK = 6 '[n]  เหตุผลที่ต้องการ
Private Const CONST_RENT_PER_YEAR = 7 '[n]  ประมาณการเช่าต่อปี
Private Const CONST_REQ_PRIORITY_NO = 8
Private Const CONST_EQ_TYPE_NAME = 9
Private Const CONST_RENT_GROUP_CODE = 10
Private Const CONST_DESCRIPTION = 11
Private Const CONST_POINT = 12
Private Const CONST_EQ_TYPE_CODE = 13 '[n]  รหัสเครื่องจักรกล
Private Const CONST_RENT_GROUP_NAME = 14 '[n]  กลุ่มเครื่องจักรกล
Private Const CONST_COL_COUNT = 15

Private Const COLL_DOH_ID = 0
Private Const COLL_DOH_NO = 1
Private Const COLL_RENT_GROUP_NAME = 2
Private Const COLL_ROW = 3
Private Const COLL_COUNT = 4


'################### CONST From Service  ###################
Private Const CONST_SER_COL_COUNT = 15
Private Const CONST_SER_REQ_PRIORITY_NO = 0
Private Const CONST_SER_REQ_PRIORITY_DESC = 1
Private Const CONST_SER_POINT = 2
Private Const CONST_SER_EQ_TYPE_CODE = 3
Private Const CONST_SER_EQ_TYPE_NAME = 4
Private Const CONST_SER_RENT_GROUP_CODE = 5
Private Const CONST_SER_RENT_GROUP_NAME = 6
Private Const CONST_SER_EQ_DESCRIPTION = 7
Private Const CONST_SER_REQ_REMARK = 8
Private Const CONST_SER_ADD_QTY = 9
Private Const CONST_SER_REPLACE_QTY = 10
Private Const CONST_SER_EST_RENT = 11
Private Const CONST_SER_DOH_COUNT = 12
Private Const CONST_SER_DOH_ID = 13
Private Const CONST_SER_DOH_NO = 14

Private Const CONST_SERVICE_INSERT = "1"
Private Const CONST_SERVICE_UPDATE = "2"

Private Const CONST_EQ_REQ_STATUS_D = "D" 'อยู่ระหว่างจัดทำข้อมูล
Private Const CONST_EQ_REQ_STATUS_C = "C" 'ส่งส่วนกลางพิจารณา
Private Const CONST_PASS_CENTER = "เสนอส่วนกลาง"
Private Const CONST_CANCEL_CENTER = "ยกเลิกเสนอส่วนกลาง"

Private Const CONST_DOH_INDEX_GRID = "0" 'Index ของ Row ใน Grid
Private Const CONST_DOH_ROW = "1"
Private Const CONST_DOH_DOH_ID = "2"
Private Const CONST_DOH_COUNT = "3"

'########################## Detail เฉพาะ type  เครื่องจักรกลทดแทน ###########
Private Const CONST_COL_COUNT_D = 5
Private Const CONST_DOH_NO_D = 0  '[n]   หมายเลขเครื่องจักร
Private Const CONST_DOH_DESC_D = 1 '[n] รายละเอียดเครื่องจักร
Private Const CONST_DOH_ID_D = 2 '[n]   ID เครื่องจักร
Private Const CONST_DETAIL_ID_D = 3 '[n]   ID แผนจัดหา
Private Const CONST_FLAG_APPROVE_D = 4 '[n]   Flag อนุมัติ

Private bHavePeriod As Boolean

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Public Property Let pIn_Out(pData As String)
   mIn_Out = pData
End Property


Private Sub InitCombo()
On Error GoTo ErrHandle

   If Not LoadDataCboReqPriority(cboReqPriority, mReqPriority(), mCountReqPriority, True) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not bHavePeriod Then
      Call MsgBox("ไม่สามารถเพิ่มข้อมูลได้ เนื่องจาก ไม่พบช่วงเวลาบันทึกความต้องการประจำปี " & txtBudgetYear.Text, , MSG_TITLE_QUESTION)
      GoTo BEFORE_EXIT
   End If
   iMode = Add
   iModeDetail = Initial
   
   Call manageButton(iMode)
   Call manageButtonDetail(iModeDetail)
   cmdAddDetail.enabled = True
   
   mCheckCancal = False
   Call GetLastSignName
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

Private Sub Case_AddData(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
   If blnAdd Then
      cmdEditDetail.Caption = "บันทึกรายการ"
      cmdDeleteDetail.Caption = "ยกเลิกรายการ"
   Else
      cmdEditDetail.Caption = "แก้ไขรายการ"
      cmdDeleteDetail.Caption = "ลบรายการ"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   Err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub


Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearField
   cboReqPriority.listindex = 0
   txtStrunt.Text = 0
   txtReqQuantity.Text = 0
   mFlagClickCmdDohNoFirst = True
   
   iModeDetail = Add
   Call manageButtonDetail(iModeDetail)
   
   mLock.UnlockUI
   
   cboReqPriority.SetFocus
   Set mTMpCollection = New Collection
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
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

   If iMode = Add Then
      iMode = Initial
      iModeDetail = Accept
      Call ClearField
      Call ClearGrid
      Call manageButton(iMode)
      Call manageButtonDetail(iModeDetail)
      cmdAdd.Visible = False
   ElseIf iMode = edit Then
      iMode = Ready
      iModeDetail = Initial
      Call GetEquipRequest(0)
      Call manageButton(iMode)
      Call manageButtonDetail(iModeDetail)
   End If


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

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   If iModeDetail = Add And grdEX.ItemCount <= 0 Then
   
      iModeDetail = Initial
   ElseIf iModeDetail = edit Or (iModeDetail = Add And grdEX.ItemCount > 0) Then
      'Dim a As Variant

      iModeDetail = Ready
   End If
   
   Call manageButtonDetail(iModeDetail)
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirmPre_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ConfirmPre
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirmPre_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ConfirmPre()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = "ส่งข้อมูล" & cmdConfirmPre.Caption
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      'mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not UpdateConfirmPre Then GoTo BEFORE_EXIT
   

   Call GetData
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmPre")
   Err.Raise gErrhandler.LastErrNo, "ConfirmPre", gErrhandler.LastErrMsg
End Sub

Private Function UpdateConfirmPre() As Boolean
On Error GoTo ErrHandle
   Dim sData As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim pTmp1 As String

   UpdateConfirmPre = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mEqReqStatus <> "" Then
      If mEqReqStatus = CONST_EQ_REQ_STATUS_D Then
         pTmp1 = CONST_EQ_REQ_STATUS_C 'ส่งส่วนกลางพิจารณา
      Else
         pTmp1 = CONST_EQ_REQ_STATUS_D 'อยู่ระหว่างจัดทำข้อมูล
      End If
   Else
      pTmp1 = CONST_EQ_REQ_STATUS_D 'อยู่ระหว่างจัดทำข้อมูล
   End If
   mEqReqStatus = pTmp1
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_REQ_ID", mEqReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_REQ_STATUS", mEqReqStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdStatusEquipRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Confirm Data Complete
   Call GetResMsg(0, "ส่งข้อมูล" & cmdConfirmPre.Caption & "เรียบร้อย", , vbInformation, MSG_TITLE_INFORMATION)

   UpdateConfirmPre = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateConfirmPre")
   Err.Raise gErrhandler.LastErrNo, "UpdateConfirmPre", gErrhandler.LastErrMsg
End Function


Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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

   Call MycmdDelete_Click
   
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

Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      'mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = Initial
   iModeDetail = Initial
   
   mArray.Clear
   mGridEX.Rebind
   Set mColDohID = New Collection
   
   txtBudgetYear.Text = ""
   cboReqPriority.Text = ""
   Call ClearField(, True)
   Call manageButton(iMode)
   Call manageButtonDetail(iModeDetail)

   grdEX.enabled = False
   cmdAddDetail.Visible = False
   cmdAdd.Visible = False
   cmdAdd.enabled = False
   cmdExit.Visible = True
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

DeleteData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EQ_REQ_ID", mEqReqID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_DelEquipRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function


Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Long
   Dim iRow As Long
   Dim tmpColl As Collection
   iRow = grdEX.row

   mArray.Remove (iRow)
   mGridEX.Rebind

   Dim pData2() As String
   Set tmpColl = New Collection
   

   Call DeleteCollection(mColDohID, iRow)
   
   If grdEX.ItemCount <= 0 Then
      Call manageButton(iMode)
      Call ClearField
      iModeDetail = Initial
      Call manageButtonDetail(iModeDetail)
      cmdSave.Visible = True
      cmdSave.enabled = True
      cmdCancel.Visible = True
      cmdCancel.enabled = True
   Else
      iModeDetail = Ready
      Call manageButtonDetail(iModeDetail)
   End If
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub sumAddAndRequest()
On Error GoTo ErrHandle
   Dim pTmpAdd As Long
   Dim pTmpRequest As Long
   
   pTmpAdd = val(Trim$(txtAddQuantity.Text))
   pTmpRequest = val(Trim$(txtStrunt.Text))
   
   txtReqQuantity.Text = CStr(pTmpAdd + pTmpRequest)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "sumAddAndRequest")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LstDataDohID
   Call sumAddAndRequest

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LstDataDohID() As Boolean
On Error GoTo ErrHandle
   Dim frm As frmEMSS177_1
   Dim data(4) As String
   Dim i As Long
   Dim pGridRow As Long
   Dim pData2() As String
   Dim tmpRow As Long
   Set frm = New frmEMSS177_1
   
   tmpRow = grdEX.row
   If iModeDetail = edit Or iModeDetail = Add Then
      Set frm.DOH_COLL = mTMpCollection
   End If
   
   If iModeDetail = Add Then frm.GRID_ROW = mArray.ItemCount + 1
   
   Load frm
   
   frm.Show vbModal
   If Not frm.gConfirmOK Then
      Set mTMpCollection = CloneCollection(mColDohID, grdEX.row)
      GoTo BEFORE_EXIT
   End If
   Set mTMpCollection = frm.DOH_COLL
   txtStrunt.Text = frm.DOH_COLL.count
   

BEFORE_EXIT:
   Unload frm
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LstDataDohID")
   Err.Raise gErrhandler.LastErrNo, "LstDataDohID", gErrhandler.LastErrMsg
End Function


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   If grdEX.ItemCount <= 0 Then
      Call ClearField
      iModeDetail = Initial
   Else
      iModeDetail = Ready
   End If
   
   Call manageButton(iMode)
   Call manageButtonDetail(iModeDetail)
   
   mCheckCancal = False
   
   mLock.UnlockUI
   
   If grdEX.enabled Then Call stbDetail.Click_Tab(0): grdEX.SetFocus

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


Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mRowCurrent As Long
   
    If Not mArray Is Nothing Then
      If mArray.ItemCount > 0 Then
         mRowCurrent = grdEX.row - 1
         Call FillData
      End If
   End If
   
   Set mTMpCollection = CloneCollection(mColDohID, grdEX.row)
   iModeDetail = edit
   Call manageButtonDetail(iModeDetail)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CloneCollection(collFr As Collection, row As Long) As Variant
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim data() As String
   Dim TmpCol As Collection
   Dim tmp As Collection
   Set TmpCol = New Collection
   
   For i = 1 To collFr.count
      Set tmp = collFr(i)
      If tmp.count < 1 Then GoTo NEXT_LOOP
      data = tmp(1)
      If data(COLL_ROW) <> row Then GoTo NEXT_LOOP
      ReDim data(COLL_COUNT) As String
      data = tmp(1)
      If data(COLL_DOH_ID) <> "" And data(COLL_ROW) = row Then
         For j = 1 To tmp.count
            data = tmp(j)
            TmpCol.Add data
         Next j
         Exit For
      End If
NEXT_LOOP:
   Next i
   
   Set CloneCollection = TmpCol
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneCollection")
   Err.Raise gErrhandler.LastErrNo, "CloneCollection", gErrhandler.LastErrMsg
End Function
Private Sub cmdEqType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   
   frm.gOPTION_STATUS = True
   
   Load frm
   frm.Show vbModal
      
   If Not frm.SelectCancel Then
      mEQTypeCode = frm.gId
      mEQTypeName = frm.gDesc
      txtEqTypeCode.Text = mEQTypeCode
      txtEqTypeName.Text = mEQTypeName
   End If
   
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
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


Private Sub cmdMachineOrgPre_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If

   Dim frm As frmEMSS177_3
   Set frm = New frmEMSS177_3

   Let frm.gBUDGET_YEAR = mBudgetYear
   Let frm.gORG_ID = mOrgId

   Load frm
    frm.Show vbModal

   If Not frm.SelectCancel Then

   End If

   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineOrgPre_Click")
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
Dim ErrCode As Long
Dim tmpArray As CgrdArray

'#############  Load Form Preview ################
   Load frmPreview
   Call CloneCGridArray(mArray, tmpArray)
   Set mClsReport = New clsRptEMSS177
   Call mClsReport.AddParam(cboSignName.Text, "SIGN_NAME")
   If mskDate.Text <> gConstMskDate Then
      Call mClsReport.AddParam(mskDate.Text, "SIGN_DATE")
   Else
      Call mClsReport.AddParam("", "SIGN_DATE")
   End If
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArray
   Call mClsReport.AddParam(txtBudgetYear.Text, "BUDGET_YEAR")
'      frmPreview.mSVSP.SaveFile = True
'      frmPreview.mSVSP.FileName = gAppPathReport & SCREEN_ID & ".csv"
'      Call frmPreview.mSVSP.OpenSaveFile

   
'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

   
BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS139
   Set frm = New frmEMSS139
   
   frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   frm.gOPTION_STATUS = True
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mRentGroupCode = frm.RENT_GROUP_CODE
      mRentGroupName = frm.RENT_GROUP_NAME
      txtRentGroupCode.Text = mRentGroupCode
      txtRentGroupName.Text = mRentGroupName
   End If
   
   Unload frm
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Dim TmpCol As Collection
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String

   Dim pServiceOption As String
   Dim pEqReqStatus As String
   
   Dim pReqPriorityNo As String
   Dim pEqTypeCode As String
   Dim pRentGroupCode As String
   Dim pDescription As String
   Dim pReqRemark As String
   Dim pReqStrunt As String
   Dim pAddQuantity As String
   Dim pReqQuantity As String
   Dim pRentPerYear As String

   Dim pTmpDohID As String
   Dim pDohIDCount As String
   Dim pTmpRowInGrid As String
   Dim pTmpDohIDRecord As String
   
   Dim pData2() As String

   Dim i As Long
   Dim j As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   pSASD = gSaSc.SASDAlloc
   
   If grdEX.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(0)
      mLock.UnlockUI:
      If cboReqPriority.enabled Then
         cboReqPriority.SetFocus
      ElseIf cmdSaveDetail.enabled Then
         cmdSaveDetail.SetFocus
      ElseIf cmdAddDetail.enabled Then
        cmdSave.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboSignName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ลงชื่อ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI: If cboSignName.enabled Then cboSignName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate.Text, True, , "ลงวันที่", , False) Then
      Call stbDetail.Click_Tab(1)
      mLock.UnlockUI: If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   For i = 1 To mArray.ItemCount
      pReqPriorityNo = mArray.data(i, CONST_REQ_PRIORITY_NO)
      pEqTypeCode = mArray.data(i, CONST_EQ_TYPE_CODE)
      pRentGroupCode = mArray.data(i, CONST_RENT_GROUP_CODE)
      pDescription = mArray.data(i, CONST_DESCRIPTION)
      pReqRemark = mArray.data(i, CONST_REQ_REMARK)
      pReqStrunt = mArray.data(i, CONST_REQ_STRUNT)
      pAddQuantity = mArray.data(i, CONST_ADD_QUANTITY)
      pReqQuantity = mArray.data(i, CONST_REQ_QUANTITY)
      pRentPerYear = mArray.data(i, CONST_RENT_PER_YEAR)
      pDohIDCount = val(pReqStrunt)

      If pReqStrunt = "" Then pReqStrunt = "0"
      If Not SASDAddVar_Array(gSaSc, pSASD, "REQ_PRIORITY_NO", Trim$(pReqPriorityNo), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_TYPE_CODE", Trim$(pEqTypeCode), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_GROUP_CODE", Trim$(pRentGroupCode), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_DESCRIPTION", Trim$(pDescription), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REQ_REMARK", Trim$(pReqRemark), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ADD_QTY", Trim$(pAddQuantity), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REPLACE_QTY", Trim$(pReqStrunt), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EST_RENT", Trim$(pRentPerYear), i - 1) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_COUNT", Trim$(pReqStrunt), i - 1) Then GoTo BEFORE_EXIT
      
      pTmpDohID = "DOH_ID" & "[" & i - 1 & "]"
      ReDim pData2(pReqStrunt) As String
      Set TmpCol = GetColection(mColDohID, i)
      
      If Not TmpCol Is Nothing Then
         For j = 1 To TmpCol.count
            pData2 = TmpCol(j)
            pTmpDohIDRecord = pData2(COLL_DOH_ID)
            'data(COLL_ROW))
            If pTmpDohIDRecord = "" Then Exit For
            If Not SASDAddVar_Array(gSaSc, pSASD, pTmpDohID, Trim$(pTmpDohIDRecord), j - 1) Then GoTo BEFORE_EXIT
         Next j
      End If
      
   Next i

   If iMode = Add Then
      pServiceOption = CONST_SERVICE_INSERT
      pEqReqStatus = CONST_EQ_REQ_STATUS_C
   Else
      pServiceOption = CONST_SERVICE_UPDATE
      'pEqReqStatus = CONST_EQ_REQ_STATUS_C
   End If
   
   If iMode = Add Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "EQ_REQ_STATUS", pEqReqStatus) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_REQ_ID", mEqReqID) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", pServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(mBudgetYear)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdEX.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_CREATE_NAME", cboSignName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGN_CREATE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   
      'Call Service
   If Not CallService(gSaSc, "E1_InsEquipRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   If iMode = Add Then
      Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   Else 'Call Message Show Edit Data Complete
      Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   iMode = Ready
   iModeDetail = Initial
   
   
   Call manageButton(iMode)
   Call manageButtonDetail(iModeDetail)
   mCheckCancal = True
   
   Call GetData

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


Private Function GetEquipRequest(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim pCode As String
   Dim pData() As String
   Dim pData2() As String
   Dim sDOC_NO As String, sDoc_no_like As String
   Dim sDOH_ID As String
   Dim sDateFrom As String
   Dim sDateTo As String
   Dim sFormat As String
   Dim sFlagCurrent As String
   Dim sFlagCurrentTmp As String
   Dim pDataReturn() As String
   Dim lngRowCount As Long, lngColCount As Long
   Dim TmpCol As Collection
   Dim RowCount As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim i As Long
   Dim j As Long

   Dim pTmpPriorityNo As String
   Dim pTmpPriorityDesc As String
   
   Dim pTmpDohCount As Long
   Dim pTmp1 As String
   Dim pTmp2 As String
   
   Dim pTmpAddQty As Long
   Dim pTmpRequestQty As Long

   
   GetEquipRequest = False
   mHaveDataBudgetYear = False

   Set TmpCol = New Collection
   mArray.Clear
   
   pSASD = gSaSc.SASDAlloc

   'input Data
   mBudgetYear = Trim$(txtBudgetYear.Text)

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(mBudgetYear)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E1_GetEquipRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")
   If pCode <> RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, rcode, , , False, "ความต้องการเครื่องจักรกล") Then GoTo BEFORE_EXIT
   Else
      If MsgBox(GetMsg(Load_Data_Fail, "ปีงบประมาณที่ระบุ ยังไม่เคยบันทึกข้อมูลความต้องการประจำปี " & vbNewLine & "ต้องการเพิ่มข้อมูลใช่หรือไม่"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
      ErrCode = pCode
      GetEquipRequest = True
      GoTo BEFORE_EXIT
   End If
   
   ' Get Data From Service
   mEqReqID = SASDGetValue(gSaSc, rcode, "EQ_REQ_ID")
   mBudgetYear = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   mOrgId = SASDGetValue(gSaSc, rcode, "ORG_ID")
   mEqReqStatus = SASDGetValue(gSaSc, rcode, "EQ_REQ_STATUS")
   mCreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   mCreateDatetime = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   mUpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   mUpdateDatetime = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   
   cboSignName.Text = SASDGetValue(gSaSc, rcode, "SIGN_CREATE_NAME")
   mskDate.Text = IIf(SASDGetValue(gSaSc, rcode, "SIGN_CREATE_DATE") <> "", ThaiDate(SASDGetValue(gSaSc, rcode, "SIGN_CREATE_DATE")), gConstMskDate)
   
   ' Fill Data
   txtBudgetYear.Text = mBudgetYear
   mHaveDataBudgetYear = True
   
   ' ********** Get ข้อมูลรายละเอียดความต้องการเครื่องจักรกล (ในตาราง)**********
   ' Get Record Count From Service
   sData = SASDGetValue(gSaSc, rcode, "RECORD_COUNT")
   RowCount = val(sData)

   If RowCount < 1 Then GoTo BEFORE_EXIT

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, RowCount, CONST_SER_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   ReDim pData(CONST_SER_COL_COUNT - 1) As String

   Set mColDohID = New Collection
      
   For i = 0 To RowCount - 1
   
      ReDim pData(CONST_SER_COL_COUNT) As String
      Call cls.SetValue(i, "RECORD")
      
      pTmp1 = cls.GetValue(i)
      pData(CONST_REQ_PRIORITY_NO) = cls.GetValue(i)
      pTmpPriorityDesc = cls.GetValue(i)
      pData(CONST_POINT) = cls.GetValue(i)
      pData(CONST_REQ_PRIORITY_DESC) = pData(CONST_POINT) & " : " & pTmpPriorityDesc
      pData(CONST_EQ_TYPE_CODE) = cls.GetValue(i)
      pData(CONST_EQ_TYPE_NAME) = cls.GetValue(i)
      pData(CONST_RENT_GROUP_CODE) = cls.GetValue(i)
      pData(CONST_RENT_GROUP_NAME) = cls.GetValue(i)
      pData(CONST_DESCRIPTION) = cls.GetValue(i)
      pData(CONST_REQ_REMARK) = cls.GetValue(i)
      pTmpAddQty = val(cls.GetValue(i))
      pTmpRequestQty = val(cls.GetValue(i))
      pData(CONST_ADD_QUANTITY) = pTmpAddQty
      pData(CONST_REQ_STRUNT) = pTmpRequestQty
      
      If pData(CONST_RENT_GROUP_NAME) <> "" Then
         pData(CONST_REQ_DETAIL) = pData(CONST_RENT_GROUP_NAME)
         pData(CONST_TYPE_RENT_GROUP_CODE) = pData(CONST_EQ_TYPE_CODE) & "-" & pData(CONST_RENT_GROUP_CODE)
      Else
         pData(CONST_REQ_DETAIL) = pData(CONST_DESCRIPTION)
         pData(CONST_TYPE_RENT_GROUP_CODE) = ""
      End If
      
      pData(CONST_REQ_QUANTITY) = pTmpAddQty + pTmpRequestQty
      pData(CONST_RENT_PER_YEAR) = cls.GetValue(i)

      mArray.Add pData
      
      Set cls2 = New clsPipeData
      pTmp1 = gSaSc.SASDGetValue(rcode, "ROW_COUNT" & "[" & i & "]")
      pTmpDohCount = val(pTmp1)
      
      Call cls2.init(gSaSc, RowPipe, pTmpDohCount, 1, rcode)
      Set TmpCol = New Collection
      For j = 0 To pTmpDohCount - 1
         ReDim pData2(COLL_COUNT) As String
         Call cls2.SetValue(j, "RECORD[" & i & "]")
         pData2(COLL_DOH_ID) = cls2.GetValue(j)
         pData2(COLL_DOH_NO) = Format_Machine(cls2.GetValue(j))
         pData2(COLL_RENT_GROUP_NAME) = cls2.GetValue(j)
         pData2(COLL_ROW) = i + 1
         TmpCol.Add pData2
      Next j
      If j = 0 Then
         ReDim pData2(COLL_COUNT) As String
         pData2(COLL_ROW) = i + 1
         TmpCol.Add pData2
      End If
      mColDohID.Add TmpCol
   Next i

   ' วาดลง Grid
   mGridEX.Rebind
   
   GetEquipRequest = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipRequest")
   Err.Raise gErrhandler.LastErrNo, "GetEquipRequest", gErrhandler.LastErrMsg
End Function


Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   bFlagSaveDtlClick = True
   
   Dim row As Long
   Dim strFindROw As String
   If Not ValidateDataDetail Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtEqTypeCode.Text)) > 0 And txtEqTypeName.Text = "" Then
      mLock.UnlockUI
      Call txtEqTypeCode_KeyDown(13, 0)
      If mFlagCheckKeyEnter Then
         bFlagSaveDtlClick = False
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtRentGroupCode.Text)) > 0 And txtRentGroupName.Text = "" Then
      mLock.UnlockUI
      Call txtRentGroupCode_KeyDown(13, 0)
      If mFlagCheckKeyEnter Then
         bFlagSaveDtlClick = False
         GoTo BEFORE_EXIT
      End If
   End If
   
   row = grdEX.row
   strFindROw = cboReqPriority.Text
   
   If iModeDetail = Add Then
      If Not InsertDetailInGrid Then
         bFlagSaveDtlClick = False
         GoTo BEFORE_EXIT
      End If
      row = row + 1
   Else
      If Not UpdateDetailInGrid Then
         bFlagSaveDtlClick = False
         GoTo BEFORE_EXIT
      End If
   End If
      
   If iModeDetail = Add Then
      Set mTMpCollection = New Collection
      iModeDetail = Add
      Call ClearField(Add)
   Else
      iModeDetail = Ready
      Call FillData
   End If
   grdEX.row = mArray.FindPattern(CONST_REQ_PRIORITY_DESC, strFindROw)
   Call manageButtonDetail(iModeDetail)
  
  If iModeDetail = Add Then
   mLock.UnlockUI
   If mArray.ItemCount < 5 Then cboReqPriority.listindex = mArray.ItemCount
   cboReqPriority.SetFocus
  End If
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function InsertDetailInGrid() As Boolean
On Error GoTo ErrHandle

   Dim pData() As String
   
   Dim pReqPriorityNo As String
   Dim pReqPriorityDesc As String
   Dim pReqStrunt As String
   Dim pEqTypeCode As String
   Dim pEqTypeName As String
   Dim pRentGroupCode As String
   Dim pRentGroupName As String
   Dim pDescription As String
   Dim pReqQuantity As String
   Dim pReqRemark As String
   Dim pAddQuantity As String
   Dim pRentPerYear As String
   Dim tmpCollection As Collection
   Dim data() As String
   
   Dim pTotal As Long

   InsertDetailInGrid = False

   Call GetReqPriorityNo

   pReqPriorityNo = mReqPriorityNo
   pReqPriorityDesc = cboReqPriority.Text
   pReqStrunt = Trim$(txtStrunt.Text)
   pEqTypeCode = Trim$(txtEqTypeCode.Text)
   pEqTypeName = Trim$(sEqTypeNameTemp)
   pRentGroupCode = Trim$(txtRentGroupCode.Text)
   pRentGroupName = Trim$(sRentGroupNameTemp)
   pDescription = Trim$(txtDescription.Text)
   pReqQuantity = Trim$(txtReqQuantity.Text)
   pReqRemark = Trim$(txtReqRemark.Text)
   pAddQuantity = Trim$(txtAddQuantity.Text)
   pRentPerYear = Trim$(txtRentPerYear.Text)
      
   pTotal = val(pAddQuantity) + val(pReqStrunt)
   
   ReDim pData(CONST_COL_COUNT) As String
   
   pData(CONST_REQ_PRIORITY_DESC) = pReqPriorityDesc
   If txtRentGroupName.Text <> "" Then
      pData(CONST_EQ_TYPE_CODE) = pEqTypeCode
      pData(CONST_RENT_GROUP_NAME) = pRentGroupName
   Else
      pRentGroupName = ""
      pData(CONST_EQ_TYPE_CODE) = ""
      pData(CONST_RENT_GROUP_NAME) = pDescription
   End If
   
   pData(CONST_REQ_QUANTITY) = str(pTotal)
   pData(CONST_ADD_QUANTITY) = pAddQuantity
   pData(CONST_REQ_STRUNT) = pReqStrunt
   pData(CONST_REQ_REMARK) = pReqRemark
   pData(CONST_RENT_PER_YEAR) = pRentPerYear
   pData(CONST_REQ_PRIORITY_NO) = pReqPriorityNo
   pData(CONST_EQ_TYPE_NAME) = pEqTypeName
   pData(CONST_RENT_GROUP_CODE) = pRentGroupCode
   pData(CONST_DESCRIPTION) = pDescription
   
   If txtRentGroupName.Text <> "" Then
      pData(CONST_REQ_DETAIL) = pRentGroupName
      pData(CONST_TYPE_RENT_GROUP_CODE) = pEqTypeCode & "-" & pRentGroupCode
   Else
      pData(CONST_REQ_DETAIL) = pDescription
      pData(CONST_TYPE_RENT_GROUP_CODE) = ""
   End If
   
   mArray.Add pData
   mGridEX.Rebind
   
   ReDim data(COLL_COUNT) As String
   
   Set tmpCollection = New Collection
   If mTMpCollection.count > 0 Then
      Set tmpCollection = mTMpCollection
   Else
      Set tmpCollection = New Collection
      data(COLL_ROW) = mArray.ItemCount
      tmpCollection.Add data
   End If

   
   mColDohID.Add tmpCollection
   
   InsertDetailInGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertDetailInGrid")
   Err.Raise gErrhandler.LastErrNo, "InsertDetailInGrid", gErrhandler.LastErrMsg
End Function

Private Function UpdateDetailInGrid() As Boolean
On Error GoTo ErrHandle

   Dim pData() As String
   Dim pReqPriorityNo As String
   Dim pReqPriorityDesc As String
   Dim pReqStrunt As String
   Dim pEqTypeCode As String
   Dim pEqTypeName As String
   Dim pRentGroupCode As String
   Dim pRentGroupName As String
   Dim pDescription As String
   Dim pReqQuantity As String
   Dim pReqRemark As String
   Dim pAddQuantity As String
   Dim pRentPerYear As String
   Dim pTotal As Long

   UpdateDetailInGrid = False

   Call GetReqPriorityNo

   pReqPriorityNo = mReqPriorityNo
   pReqPriorityDesc = cboReqPriority.Text
   pReqStrunt = mTMpCollection.count   ' Trim$(txtStrunt.Text)
   pEqTypeCode = Trim$(txtEqTypeCode.Text)
   pEqTypeName = Trim$(txtEqTypeName.Text)
   pRentGroupCode = Trim$(txtRentGroupCode.Text)
   pRentGroupName = Trim$(txtRentGroupName.Text)
   pDescription = Trim$(txtDescription.Text)
   pReqQuantity = Trim$(txtReqQuantity.Text)
   pReqRemark = Trim$(txtReqRemark.Text)
   pAddQuantity = Trim$(txtAddQuantity.Text)
   pRentPerYear = Trim$(txtRentPerYear.Text)
   
   If txtRentGroupName.Text <> "" Then
      mArray.data(grdEX.row, CONST_REQ_DETAIL) = pRentGroupName
      mArray.data(grdEX.row, CONST_TYPE_RENT_GROUP_CODE) = pEqTypeCode & "-" & pRentGroupCode
   Else
      mArray.data(grdEX.row, CONST_REQ_DETAIL) = pDescription
      mArray.data(grdEX.row, CONST_TYPE_RENT_GROUP_CODE) = ""
   End If
   
   If pRentGroupName = "" Then
   
   End If
   mArray.data(grdEX.row, CONST_REQ_PRIORITY_DESC) = pReqPriorityDesc
   mArray.data(grdEX.row, CONST_EQ_TYPE_CODE) = pEqTypeCode
   mArray.data(grdEX.row, CONST_RENT_GROUP_NAME) = pRentGroupName
   mArray.data(grdEX.row, CONST_REQ_QUANTITY) = pReqQuantity
   mArray.data(grdEX.row, CONST_ADD_QUANTITY) = pAddQuantity
   mArray.data(grdEX.row, CONST_REQ_STRUNT) = pReqStrunt
   mArray.data(grdEX.row, CONST_REQ_REMARK) = pReqRemark
   mArray.data(grdEX.row, CONST_RENT_PER_YEAR) = pRentPerYear
   mArray.data(grdEX.row, CONST_REQ_PRIORITY_NO) = pReqPriorityNo
   mArray.data(grdEX.row, CONST_EQ_TYPE_NAME) = pEqTypeName
   mArray.data(grdEX.row, CONST_RENT_GROUP_CODE) = pRentGroupCode
   mArray.data(grdEX.row, CONST_DESCRIPTION) = pDescription
      
   Call ReplaceCollection(mColDohID, mTMpCollection, grdEX.row)
   mGridEX.Rebind
   
  ' GrdEX.row = mCArray.FindPattern(CONST_BUDGET_YEAR, tmpYear)
   
   UpdateDetailInGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDetailInGrid")
   Err.Raise gErrhandler.LastErrNo, "UpdateDetailInGrid", gErrhandler.LastErrMsg
End Function
Private Function DeleteCollection(colle As Collection, index As Long) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim count As Long
   Dim tmp As Collection
   Dim data() As String
   count = 1
   For i = 1 To colle.count
      ReDim data(COLL_COUNT) As String
      Set tmp = colle(i)
      If tmp.count < 1 Then GoTo NEXT_LOOP
      data = tmp(1)
      
      If data(COLL_ROW) = index Then
         colle.Remove i
         Exit For
      End If
NEXT_LOOP:
   Next i
   
   For i = 1 To colle.count
      ReDim data(COLL_COUNT) As String
      Set tmp = colle(i)
      If tmp.count < 1 Then GoTo NEXT_LOOP2
      For j = 1 To tmp.count
         data = tmp(1)
         data(COLL_ROW) = i
         tmp.Remove (1)
         tmp.Add data
      Next j
NEXT_LOOP2:
   Next i
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteCollection")
   Err.Raise gErrhandler.LastErrNo, "DeleteCollection", gErrhandler.LastErrMsg
End Function
Private Function GetColection(colle As Collection, index As Long) As Collection
On Error GoTo ErrHandle
   Dim i As Long
   Dim tmp As Collection
   Dim data() As String
   
   For i = 1 To colle.count
      ReDim data(COLL_COUNT) As String
      Set tmp = colle(i)
      If tmp.count <= 0 Then GoTo NEXT_LOOP
      data = tmp(1)
      If val(data(COLL_ROW)) = index Then
         Set GetColection = tmp
         GoTo BEFORE_EXIT
      End If
NEXT_LOOP:
   Next i
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetColection")
   Err.Raise gErrhandler.LastErrNo, "GetColection", gErrhandler.LastErrMsg
End Function

Private Function ReplaceCollection(collOld As Collection, collNew As Collection, row As Long)
On Error GoTo ErrHandle
   Dim i As Long
   Dim count As Long
   Dim countCol As Long
   Dim tmp As Collection
   Dim data() As String
   count = 1
   countCol = collOld.count
   For i = 1 To countCol
      ReDim data(COLL_COUNT) As String
      Set tmp = collOld(i)
      If tmp.count = 0 Then GoTo NEXT_LOOP
      data = tmp(1)
      If data(COLL_ROW) = row Then
         collOld.Remove count
         Exit For
      Else
         count = count + 1
      End If
      If count - 1 = collOld.count Then Exit For
NEXT_LOOP:
   Next i
   
   If countCol = collOld.count And collNew.count <= 0 Then GoTo BEFORE_EXIT
   
   Set tmp = New Collection
   For i = 1 To collNew.count
      ReDim data(COLL_COUNT) As String
      data = collNew(i)
      data(COLL_ROW) = row
      tmp.Add data
   Next i
   
   collOld.Add tmp
   
   count = 1
   Do
      ReDim data(COLL_COUNT) As String
      Set tmp = collOld(count)
      If tmp.count = 0 Then
         collOld.Remove (count)
         GoTo NEXT_LOOP_2
      End If
      count = count + 1
NEXT_LOOP_2:
      If count >= collOld.count Then Exit Do
   Loop
   
   
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReplaceCollection")
   Err.Raise gErrhandler.LastErrNo, "ReplaceCollection", gErrhandler.LastErrMsg
End Function

Private Function GetReqPriorityNo() As Boolean
On Error GoTo ErrHandle
   Dim pTmpComboIndex As String

   GetReqPriorityNo = False
   
   If Not cboReqPriority.listindex < 0 Then
      pTmpComboIndex = cboReqPriority.listindex
      mReqPriorityNo = mReqPriority(pTmpComboIndex, 0)
   End If
   
   GetReqPriorityNo = True

BEFORE_EXIT:
   'Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   'Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetReqPriorityNo")
   Err.Raise gErrhandler.LastErrNo, "GetReqPriorityNo", gErrhandler.LastErrMsg
End Function


Private Function ValidateDataDetail() As Boolean
On Error GoTo ErrHandle
Dim i As Long
   ValidateDataDetail = False
   
   If cboReqPriority.Text = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblReqPriority.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If cboReqPriority.enabled Then cboReqPriority.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If val(txtReqQuantity.Text) <= 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, lblReqQuantity.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdDohNo.enabled Then cmdDohNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEqTypeCode.Text) = "" Then
      If Trim$(txtDescription.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล, กลุ่มเครื่องจักรกล หรือ รายละเอียดเครื่องจักร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtEqTypeCode.enabled Then txtEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(txtRentGroupCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "กรุณาระบุข้อมูล กลุ่มเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtRentGroupCode.enabled Then txtRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtReqRemark.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReqRemark.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtReqRemark.enabled Then txtReqRemark.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRentPerYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentPerYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentPerYear.enabled Then txtRentPerYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   For i = 1 To mArray.ItemCount

      If Trim$(txtEqTypeCode.Text) <> "" And Trim$(txtRentGroupCode.Text) <> "" And txtEqTypeCode.Text = mArray(i, CONST_EQ_TYPE_CODE) And Trim$(txtRentGroupCode.Text) = mArray(i, CONST_RENT_GROUP_CODE) Then
         If Not (iModeDetail = edit And i = grdEX.row) Then
            Call GetResMsg(0, "รหัส - กลุ่มเครื่องจักรกล ซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtEqTypeCode.enabled Then txtEqTypeCode.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
                 
      If Trim$(cboReqPriority.Text) = mArray(i, CONST_REQ_PRIORITY_DESC) Then
         If Not (iModeDetail = edit And i = grdEX.row) Then
            Call GetResMsg(0, lblReqPriority.Caption & "ซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If cboReqPriority.enabled Then cboReqPriority.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
      If Trim$(txtDescription.Text) = mArray(i, CONST_DESCRIPTION) And Trim$(txtEqTypeCode.Text) = "" And Trim$(txtRentGroupCode.Text) = "" Then  'CONST_REQ_DETAIL
         If Not (iModeDetail = edit And i = grdEX.row) Then
            Call GetResMsg(0, lblDescription.Caption & " ซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI: If txtDescription.enabled Then txtDescription.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
      
      
   Next i
   
   
   ValidateDataDetail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDataDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDataDetail", gErrhandler.LastErrMsg
End Function
Private Function GetData()
On Error GoTo ErrHandle

   Dim ErrCode As Long
   Dim val As Boolean
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not GetEquipRequest(ErrCode) Then GoTo BEFORE_EXIT
   
   If ErrCode = RET_DATA_NOT_FOUND Or ErrCode = ERR_CODE_NO_DATA Then

      iMode = Initial
      iModeDetail = Accept
      
      Call manageButton(iMode, cBoolTag(cmdAdd.tag))
      Call manageButtonDetail(iModeDetail)
      
      cmdAdd.Visible = True
      'cmdAdd.enabled = cBoolTag(cmdAdd.tag)
      
      cmdMachineOrgPre.Visible = True
      cmdMachineOrgPre.enabled = cBoolTag(cmdMachineOrgPre.tag)
      
   Else
      
      iMode = Ready
      iModeDetail = Accept
      
   End If
   
   
   
   If mEqReqStatus <> "" Then
      If mEqReqStatus = CONST_EQ_REQ_STATUS_D Then
         ' เปลี่ยน Caption จาก ยกเลิกเสนอส่วนกลาง ---> เสนอส่วนกลาง
         cmdConfirmPre.Caption = CONST_PASS_CENTER
         val = (iMode = Ready)
      Else
         ' เปลี่ยน Caption จาก เสนอส่วนกลาง ---> ยกเลิกเสนอส่วนกลาง
         cmdConfirmPre.Caption = CONST_CANCEL_CENTER
         val = False
      End If
   Else
      ' เปลี่ยน Caption จาก ยกเลิกเสนอส่วนกลาง ---> เสนอส่วนกลาง
         cmdConfirmPre.Caption = CONST_PASS_CENTER
         val = (iMode = Ready)
   End If
   cmdEdit.enabled = val And cBoolTag(cmdEdit.tag)
   cmdDelete.enabled = val And cBoolTag(cmdDelete.tag)
   
   cmdEdit.Visible = val And cBoolTag(cmdEdit.tag)
   cmdDelete.Visible = val And cBoolTag(cmdDelete.tag)
   
   If ErrCode = RET_DATA_NOT_FOUND Or ErrCode = ERR_CODE_NO_DATA Then GoTo BEFORE_EXIT
   
   Call manageButtonDetail(iModeDetail)
   Call manageButton(iMode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function



Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Trim$(txtBudgetYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(txtBudgetYear.Text) Or Len(Trim$(txtBudgetYear.Text)) < 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblBudgetYear.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREEN_ID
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
    
    If Not mArray Is Nothing Then Set mArray = Nothing
    If Not mGridEX Is Nothing Then Set mGridEX = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmEMSS177 = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   cmdConfirmPre.tag = "CONFIRM"
   cmdTmpCancel.tag = "CANCEL"
   cmdTmpSearch.tag = "SEARCH"
   cmdMachineOrgPre.tag = "LIST_DOH_NO"
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call InitCombo
   
   iMode = Initial
   iModeDetail = Accept
   Call manageButtonDetail(iModeDetail)
   Call manageButton(iMode)
   
   Set mColDohID = New Collection
   Call SetTab
   stbDetail.Selected(0) = True
   stbDetail.ShowMenu
   
   cmdAdd.Visible = False
   Set mColDohID = New Collection
   lbStatus.Caption = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   'txtBudgetYear.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetLastSignName()
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetLastEquipRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   

   cboSignName.Text = gSaSc.SASDGetValue(rcode, "SIGN_CREATE_NAME")
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastSignName")
   Err.Raise gErrhandler.LastErrNo, "GetLastSignName", gErrhandler.LastErrMsg
End Function
Private Function GetPeriod()
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim reqFromDate As String
   Dim reqToDate As String
   Dim idPeriod As String
   pSASD = gSaSc.SASDAlloc
   
  
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E1_LstReqPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   'Output Data
   reqFromDate = gSaSc.SASDGetValue(rcode, "REQ_FROM_DATE")
   reqToDate = gSaSc.SASDGetValue(rcode, "REQ_TO_DATE")
   idPeriod = gSaSc.SASDGetValue(rcode, "REQ_PERIOD_ID")
   If reqFromDate <> "" Then reqFromDate = Mid$(reqFromDate, 1, InStrRev(reqFromDate, "|") - 1)
   If reqToDate <> "" Then reqToDate = Mid$(reqToDate, 1, InStrRev(reqToDate, "|") - 1)
   If idPeriod <> "" Then
      lbStatus.Caption = "สามารถบันทึกข้อมูล ตั้งแต่วันที่ " & _
                         Internal2THShortDate(reqFromDate) & _
                         " - " & Internal2THShortDate(reqToDate)
      bHavePeriod = True
   Else
      lbStatus.Caption = ""
      bHavePeriod = False
   End If
   
   
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetPeriod")
   Err.Raise gErrhandler.LastErrNo, "GetPeriod", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความสำคัญ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่ม เครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการเครื่องจักรกล", 6, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ต้องการ", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่เพิ่มเติม", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ทดแทน", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลที่ต้องการ", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประมาณการเช่าต่อปี", 4, jgexAlignRight)

m_TotalWidth = 18

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mGridEX = New CGridEX
Set mArray = New CgrdArray
Set mArrayDataDohID = New CgrdArray
Call mArray.init(CONST_COL_COUNT)
Call mArrayDataDohID.init(4)
Call mGridEX.InitObject(grdEX, mArray, , False)
 grdEX.Columns(1).Width = 2000
 grdEX.Columns(2).Width = 1500
 grdEX.Columns(2).Width = 2000
 grdEX.Columns(4).Width = 1200
 grdEX.Columns(5).Width = 1200
 grdEX.Columns(6).Width = 1200
 grdEX.Columns(7).Width = 1200
 grdEX.Columns(8).Width = 1200

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function EnableControl(val As Boolean)
On Error GoTo ErrHandle
   
      cboReqPriority.enabled = val
      cmdDohNo.enabled = val
      cmdEqType.enabled = val
      cmdRentGroup.enabled = val
      
      txtDescription.Locked = Not val
      txtEqTypeCode.Locked = Not val
      txtRentGroupCode.Locked = Not val
      txtReqRemark.Locked = Not val
      txtAddQuantity.Locked = Not val
      txtRentPerYear.Locked = Not val
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   Err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Function


Private Sub manageButton(ByVal sMode As Enum_ScrMode, Optional bEnabledAdd As Boolean = False)
On Error GoTo ErrHandle

   Call SetMode(Me, sMode)
   
   cmdAdd.enabled = bEnabledAdd
   
   Select Case sMode
   
      Case Add
         txtBudgetYear.Locked = True
         cmdConfirmPre.Visible = False
         cmdMachineOrgPre.Visible = False
         cmdConfirmPre.enabled = False
         cmdMachineOrgPre.enabled = False
         cboSignName.Locked = False
         cmdDate.enabled = True
         mskDate.enabled = True
      Case edit
         txtBudgetYear.Locked = True
         cmdConfirmPre.Visible = False
         cmdMachineOrgPre.Visible = False
         cmdConfirmPre.enabled = False
         cmdMachineOrgPre.enabled = False
         cboSignName.Locked = False
         cmdDate.enabled = True
         mskDate.enabled = True
      Case Ready
         txtBudgetYear.Locked = False
         cmdConfirmPre.Visible = True
         cmdMachineOrgPre.Visible = True
         
         cmdConfirmPre.enabled = cBoolTag(IIf(cmdConfirmPre.Caption = CONST_CANCEL_CENTER, cmdTmpCancel.tag, cmdConfirmPre.tag))
         cmdMachineOrgPre.enabled = cBoolTag(cmdMachineOrgPre.tag)
         cboSignName.Locked = True
         cmdDate.enabled = False
         mskDate.enabled = False
      Case Initial
         txtBudgetYear.Locked = False
         cmdConfirmPre.enabled = False
         cmdMachineOrgPre.enabled = False
         cmdConfirmPre.Visible = False
         cmdMachineOrgPre.Visible = False
         cboSignName.Locked = True
         cmdDate.enabled = False
         mskDate.enabled = False
   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButton")
   Err.Raise gErrhandler.LastErrNo, "manageButton", gErrhandler.LastErrMsg
End Sub

Private Sub manageButtonDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

If sMode = Add Then

   grdEX.enabled = False
   cmdAddDetail.Visible = True
   cmdAddDetail.enabled = False
   cmdEditDetail.Visible = False
   cmdDeleteDetail.Visible = False
   cmdDeleteDetail.enabled = False
   cmdSaveDetail.Visible = True
   cmdSaveDetail.enabled = True
   cmdCancelDetail.Visible = True
   cmdCancelDetail.enabled = True

   EnableControl (True)
   
   cmdEditDetail.Top = cmdAddDetail.Top
   
ElseIf sMode = edit Then
   grdEX.enabled = False
   cmdAddDetail.enabled = False
   cmdAddDetail.Visible = False
   
   cmdEditDetail.Visible = True
   cmdEditDetail.enabled = False
   
   cmdDeleteDetail.Visible = False
   cmdDeleteDetail.enabled = False
   
   cmdSaveDetail.Visible = True
   cmdSaveDetail.enabled = True
   cmdCancelDetail.Visible = True
   cmdCancelDetail.enabled = True
   EnableControl (True)

   cmdEditDetail.Top = cmdAddDetail.Top
ElseIf sMode = Initial Then
   grdEX.enabled = True
   
   cmdAddDetail.enabled = True
   cmdAddDetail.Visible = True
   
   
   cmdEditDetail.Visible = True
   cmdEditDetail.enabled = False
   
   cmdDeleteDetail.Visible = True
   cmdDeleteDetail.enabled = False
   
   cmdSaveDetail.Visible = False
   cmdSaveDetail.enabled = False
   cmdCancelDetail.Visible = False
   cmdCancelDetail.enabled = False
   cmdEditDetail.Top = cmdSaveDetail.Top
   
  ' cmdAddDetail.Top = 180

   EnableControl (False)

ElseIf sMode = Ready Then

   grdEX.enabled = True
   cmdAddDetail.Visible = True
   cmdAddDetail.enabled = True
   
   cmdEditDetail.Visible = True
   cmdEditDetail.enabled = True
   
   cmdDeleteDetail.Visible = True
   cmdDeleteDetail.enabled = True
   
   cmdSaveDetail.Visible = False
   cmdSaveDetail.enabled = False
   cmdCancelDetail.Visible = False
   cmdCancelDetail.enabled = False
   

   EnableControl (False)
   
   cmdEditDetail.Top = cmdSaveDetail.Top
Else
   cmdAddDetail.Visible = True
   cmdAddDetail.enabled = False
   cmdEditDetail.Visible = True
   cmdEditDetail.enabled = False
   cmdDeleteDetail.enabled = False
   cmdDeleteDetail.Visible = True
   cmdSaveDetail.enabled = False
   cmdCancelDetail.enabled = False
   cmdSaveDetail.Visible = False
   cmdCancelDetail.Visible = False
   
   EnableControl (False)
   
End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "manageButtonDetail", gErrhandler.LastErrMsg
End Sub


Private Sub ClearField(Optional Mode As Enum_ScrMode = edit, Optional bClearHeader As Boolean = False)
On Error GoTo ErrHandle
Dim obj As control
Dim mTmpBudgetYear As String
            
   mTmpBudgetYear = txtBudgetYear.Text
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.Name <> txtBudgetYear.Name Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox And obj.Name <> mskDate.Name Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   
   cboReqPriority.listindex = 0
   cboReqPriority.Text = ""
   
   If Mode = Add Then
      If cboReqPriority.ListCount > 0 Then
         cboReqPriority.listindex = 0
      End If
   ElseIf Mode = edit Then

   End If
   
   If bClearHeader Then
      mskDate.Text = ClearMskEd(mskDate)
      cboSignName.Text = ""
   End If

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Function ClearGrid()
On Error GoTo ErrHandle

   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mArray.Clear
   mGridEX.Rebind
   Set mColDohID = New Collection
   Call initGrid
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function

' ************************** EQ_TYPE_CODE **************************
Private Function GetDataEqTypeCode(ByRef sCode As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pEqTypeCode As String

   GetDataEqTypeCode = False
   
   pEqTypeCode = Trim$(sCode)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", pEqTypeCode) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblEqType.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   GetDataEqTypeCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "GetDataEqTypeCode", gErrhandler.LastErrMsg
End Function


Private Sub grdEx_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Dim mRowCurrent As Long
   
   If Not iModeDetail = Add Then
      Call FillData
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEx1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function FillData() As Boolean
On Error GoTo ErrHandle
   Dim pEqSetTypeCode As String
   Dim pTmpCode As String
   Dim pRentGroupCode As String
   Dim pRentGroupName As String
   Dim i As Long

   'iModeDetail = Initial
   If mArray Is Nothing Then GoTo BEFORE_EXIT
   
   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   FillData = False
   
   mIndexCombo = cboReqPriority.listindex
   mReqPriorityNo = mArray(grdEX.row, CONST_REQ_PRIORITY_NO)
   cboReqPriority.Text = mArray(grdEX.row, CONST_REQ_PRIORITY_DESC)
   txtStrunt.Text = mArray(grdEX.row, CONST_REQ_STRUNT)
   txtEqTypeCode.Text = mArray(grdEX.row, CONST_EQ_TYPE_CODE)
   txtEqTypeName.Text = mArray(grdEX.row, CONST_EQ_TYPE_NAME)
   
   pRentGroupCode = mArray(grdEX.row, CONST_RENT_GROUP_CODE)
   pRentGroupName = mArray(grdEX.row, CONST_RENT_GROUP_NAME)
   
   If pRentGroupCode <> "" Then
      txtRentGroupCode.Text = mArray(grdEX.row, CONST_RENT_GROUP_CODE)
      txtRentGroupName.Text = mArray(grdEX.row, CONST_RENT_GROUP_NAME)
   Else
      txtRentGroupCode.Text = ""
      txtRentGroupName.Text = ""
   End If
   
   txtDescription.Text = mArray(grdEX.row, CONST_DESCRIPTION)
      
   'txtReqQuantity.Text = mArray(grdEX.row, CONST_REQ_QUANTITY)
   txtReqRemark.Text = mArray(grdEX.row, CONST_REQ_REMARK)
   txtAddQuantity.Text = mArray(grdEX.row, CONST_ADD_QUANTITY)
   txtRentPerYear.Text = mArray(grdEX.row, CONST_RENT_PER_YEAR)
   
   txtReqQuantity.Text = CStr(val(Trim$(txtAddQuantity.Text)) + val(Trim$(txtStrunt.Text)))
   
   txtCreateUser.Text = mCreateUser
   txtCreateDatetime.Text = ThaiDate(mCreateDatetime)
   txtUpdateUser.Text = mUpdateUser
   txtUpdateDatetime.Text = ThaiDate(mUpdateDatetime)
   
   'iModeDetail = Ready
   FillData = True
    
BEFORE_EXIT:
   If iMode <> edit And iMode <> Add Then iModeDetail = Accept
   Call manageButtonDetail(iModeDetail)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function


Private Sub stbDetail_Click(index As Integer)
On Error GoTo ErrHandle
   
   fra1.Visible = False
   fraSignName.Visible = False
   
   Select Case index
      Case 0: fra1.Visible = True
      Case 1: fraSignName.Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAddQuantity_LostFocus()
On Error GoTo ErrHandle

   Call sumAddAndRequest

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAddQuantity_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

   
   lbStatus.Caption = ""
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   iMode = Initial
   iModeDetail = Initial
   
   Call manageButtonDetail(iModeDetail)
   Call manageButton(iMode)

   Call ClearField(, True)
   Call ClearGrid
   
   cmdAdd.Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> 13 Then GoTo BEFORE_EXIT
   
   If Not CheckKeyDown_Permission(cmdTmpSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
   If Len(Trim$(txtBudgetYear.Text)) < 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call GetData
   Call GetPeriod
      

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle

   txtEqTypeName.Text = ""
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If KeyCode = 13 Then
      mFlagCheckKeyEnter = True
      If Trim$(txtEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqType Then GoTo BEFORE_EXIT
      mFlagCheckKeyEnter = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqType() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqType = False
   
   If Trim$(txtEqTypeCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEqTypeCode.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblEqType.Caption, " ข้อมูลต้องมี 2 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEqTypeCode.enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not GetDataEqTypeCode(txtEqTypeCode.Text, sEngName) Then
      mLock.UnlockUI: If txtEqTypeCode.enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   sEqTypeNameTemp = sEngName
   
   If (iModeDetail = Add Or iModeDetail = edit) Then
      txtEqTypeName.Text = sEqTypeNameTemp
   End If
   
   ValidateEqType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqType")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqType", gErrhandler.LastErrMsg
End Function
' *****************************************************************************************************



' ****************************************************************************************************************
Private Sub txtRentGroupCode_Change()
On Error GoTo ErrHandle

   txtRentGroupName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   
   If KeyCode = 13 Then
      mFlagCheckKeyEnter = True
      If Not ValidateEqType Then txtEqTypeName.Text = "":   GoTo BEFORE_EXIT
      If Not ValidateRentGroup Then txtRentGroupName.Text = "": GoTo BEFORE_EXIT
      mFlagCheckKeyEnter = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateRentGroup() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateRentGroup = False
   
   If Trim$(txtRentGroupCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCode.enabled Then txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRentGroupCode.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption, " ข้อมูลต้องมี 2 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRentGroupCode.enabled Then txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not GetDataRentGroup(txtEqTypeCode.Text, txtRentGroupCode.Text, "", sEngName, False) Then
      mLock.UnlockUI: If txtRentGroupCode.enabled Then txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sRentGroupNameTemp = sEngName

   If (iModeDetail = Add Or edit) Then
      txtRentGroupName.Text = sEngName
   End If

   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateRentGroup", gErrhandler.LastErrMsg
End Function


Public Function GetDataRentGroup(ByRef sEqTypeCode As String, ByRef sRentGroupCode As String, _
                                 ByRef sDetail As String, ByRef sRentGroupName As String, _
                                 Optional isIncludeStatus_Yes As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim pEqTypeCode As String
   Dim pRentGroupCode As String

   GetDataRentGroup = False
   
   sRentGroupName = ""
   
   pEqTypeCode = Trim$(sEqTypeCode)
   pRentGroupCode = Trim$(sRentGroupCode)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", pEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", pRentGroupCode) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblRentGroup.Caption) Then GoTo BEFORE_EXIT
'   If Not SASDShow_Return_Get(gSaSc, rcode, , , , sDetail) Then GoTo BEFORE_EXIT

   'Output Data
   If isIncludeStatus_Yes Then
      If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
         Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
                         , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   sRentGroupName = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME") 'รายละเอียด

   GetDataRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDataRentGroup")
   Err.Raise gErrhandler.LastErrNo, "GetDataRentGroup", gErrhandler.LastErrMsg
End Function

' *****************************************************************************************************


Private Sub ResetPage()
On Error GoTo ErrHandle
Dim ErrCode As Long

   mArray.Clear
   Set mColDohID = New Collection
   mGridEX.Rebind
   Call GetEquipRequest(ErrCode)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ResetPage")
   Err.Raise gErrhandler.LastErrNo, "ResetPage", gErrhandler.LastErrMsg
End Sub


Private Sub SetTab()
On Error GoTo ErrHandle

   'tab
   Call stbDetail.AddMenu("รายละเอียดความต้องการ")
   Call stbDetail.AddMenu("ลงชื่อ PS/FDR")
   stbDetail.DrawImage
   
   fra1.BackColor = COLOR_TAB_PANEL
   fraSignName.BackColor = COLOR_TAB_PANEL
   
   fra1.Width = fraMain.Width
   fra1.Height = fraMain.Height
   fra1.Top = 0
   fra1.Left = 0
   
   fraSignName.Width = fraMain.Width
   fraSignName.Height = fraMain.Height
   fraSignName.Top = 0
   fraSignName.Left = 0
   
   
   cboSignName.Clone = gCboOfficer
   cboSignName.LockLevel = cbsOffice
   
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTab")
   Err.Raise gErrhandler.LastErrNo, "setTab", gErrhandler.LastErrMsg
End Sub
